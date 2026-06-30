VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmVendaPedido 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   Caption         =   "Cadastro de Pedidos - Faturamento"
   ClientHeight    =   6375
   ClientLeft      =   120
   ClientTop       =   345
   ClientWidth     =   11460
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmVendaPedido.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11460
   Begin Threed.SSFrame FraPrincipal 
      Height          =   5925
      Left            =   30
      TabIndex        =   0
      Top             =   390
      Width           =   11385
      _Version        =   65536
      _ExtentX        =   20082
      _ExtentY        =   10451
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4600
         Left            =   240
         TabIndex        =   1
         Top             =   255
         Width           =   10935
         _ExtentX        =   19288
         _ExtentY        =   8123
         _Version        =   393216
         Tabs            =   8
         TabsPerRow      =   8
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
         TabCaption(0)   =   "           Cadastro              "
         TabPicture(0)   =   "FrmVendaPedido.frx":08CA
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "LblBloqueio"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "FraCadastroTab"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).ControlCount=   2
         TabCaption(1)   =   "            Produtos           "
         TabPicture(1)   =   "FrmVendaPedido.frx":08E6
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FraProdutoTab"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "        Parcelas      "
         TabPicture(2)   =   "FrmVendaPedido.frx":0902
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "FraParcelaTab"
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "Observações"
         TabPicture(3)   =   "FrmVendaPedido.frx":091E
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "FraObservacaoTab"
         Tab(3).ControlCount=   1
         TabCaption(4)   =   "           Fiscais            "
         TabPicture(4)   =   "FrmVendaPedido.frx":093A
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "FraFiscaisPrincipal"
         Tab(4).ControlCount=   1
         TabCaption(5)   =   "Comissões"
         TabPicture(5)   =   "FrmVendaPedido.frx":0956
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "FraComissaoPrincipal"
         Tab(5).ControlCount=   1
         TabCaption(6)   =   "Serviços"
         TabPicture(6)   =   "FrmVendaPedido.frx":0972
         Tab(6).ControlEnabled=   0   'False
         Tab(6).Control(0)=   "FraServicoPrincipal"
         Tab(6).ControlCount=   1
         TabCaption(7)   =   "Sped"
         TabPicture(7)   =   "FrmVendaPedido.frx":098E
         Tab(7).ControlEnabled=   0   'False
         Tab(7).Control(0)=   "FraObsFiscalTab"
         Tab(7).ControlCount=   1
         Begin VB.Frame FraServicoPrincipal 
            Caption         =   "FraServicoPrincipal"
            Height          =   3800
            Left            =   -74900
            TabIndex        =   245
            Tag             =   "TabSize"
            Top             =   750
            Width           =   10500
            Begin VB.Frame FraServico 
               Caption         =   "FraServico"
               Height          =   2800
               Left            =   100
               TabIndex        =   246
               Top             =   150
               Width           =   10300
               Begin VB.HScrollBar ScrollServico 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2700
                  Max             =   6010
                  SmallChange     =   600
                  TabIndex        =   251
                  Top             =   2340
                  Width           =   7400
               End
               Begin VB.Frame FraServicoBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   247
                  Top             =   2300
                  Width           =   1300
                  Begin Threed.SSCommand CmdServico 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   248
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaPedido.frx":09AA
                  End
                  Begin Threed.SSCommand CmdServico 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   249
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaPedido.frx":0CC4
                  End
                  Begin Threed.SSCommand CmdServico 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   250
                     ToolTipText     =   "Classificar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaPedido.frx":0E1E
                  End
               End
               Begin VB.Frame FraServicoBase 
                  Caption         =   "FraServicoBase"
                  Height          =   2100
                  Left            =   680
                  TabIndex        =   252
                  Top             =   120
                  Width           =   9500
                  Begin VB.Frame FraServicoNavega 
                     Caption         =   "FraServicoNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   253
                     Top             =   150
                     Width           =   32000
                     Begin MSDataGridLib.DataGrid DBGridServico 
                        Bindings        =   "FrmVendaPedido.frx":13B8
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   254
                        Top             =   250
                        Width           =   32000
                        _ExtentX        =   56436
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
                        ColumnCount     =   13
                        BeginProperty Column00 
                           DataField       =   "Produto"
                           Caption         =   "Serviço"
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
                           DataField       =   "NomeReduzido"
                           Caption         =   "Nome "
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
                           DataField       =   "Horas"
                           Caption         =   "Horas"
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
                           DataField       =   "Quantidade"
                           Caption         =   "Quant"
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
                        BeginProperty Column04 
                           DataField       =   "Unitario"
                           Caption         =   "Unitário"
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
                        BeginProperty Column05 
                           DataField       =   "Desconto"
                           Caption         =   "Desconto"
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
                        BeginProperty Column06 
                           DataField       =   "Total"
                           Caption         =   "Total"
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
                        BeginProperty Column07 
                           DataField       =   "Iss"
                           Caption         =   "Iss(%)"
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
                        BeginProperty Column08 
                           DataField       =   "Descricao1"
                           Caption         =   "Descricao 1"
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
                        BeginProperty Column09 
                           DataField       =   "Descricao2"
                           Caption         =   "Descricao 2"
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
                        BeginProperty Column10 
                           DataField       =   "Descricao3"
                           Caption         =   "Descricao 3"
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
                        BeginProperty Column11 
                           DataField       =   "Descricao4"
                           Caption         =   "Descricao 4"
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
                        BeginProperty Column12 
                           DataField       =   "Custo"
                           Caption         =   "Custo"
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
                              ColumnWidth     =   1995,024
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   494,929
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   599,811
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column05 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column06 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1604,976
                           EndProperty
                           BeginProperty Column07 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   599,811
                           EndProperty
                           BeginProperty Column08 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   4995,213
                           EndProperty
                           BeginProperty Column09 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   4995,213
                           EndProperty
                           BeginProperty Column10 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   4995,213
                           EndProperty
                           BeginProperty Column11 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   4995,213
                           EndProperty
                           BeginProperty Column12 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                        EndProperty
                     End
                  End
                  Begin VB.Frame FraServicoDados 
                     Caption         =   "                                                                                           FraServicoDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   255
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridServico 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   12
                        Left            =   3780
                        TabIndex        =   268
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridServico 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   11
                        Left            =   3495
                        TabIndex        =   267
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridServico 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   10
                        Left            =   3210
                        TabIndex        =   266
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridServico 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   9
                        Left            =   2925
                        TabIndex        =   265
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridServico 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   8
                        Left            =   2640
                        TabIndex        =   264
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridServico 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   7
                        Left            =   2355
                        Locked          =   -1  'True
                        TabIndex        =   263
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridServico 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   6
                        Left            =   2070
                        TabIndex        =   262
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridServico 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   5
                        Left            =   1785
                        TabIndex        =   261
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridServico 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   4
                        Left            =   1500
                        TabIndex        =   260
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridServico 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   1215
                        TabIndex        =   259
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridServico 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   930
                        TabIndex        =   258
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridServico 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   645
                        Locked          =   -1  'True
                        TabIndex        =   257
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridServico 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        TabIndex        =   256
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                  End
               End
               Begin VB.CommandButton CmdServicoFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaPedido.frx":13D0
                  Style           =   1  'Graphical
                  TabIndex        =   269
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdServicoPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaPedido.frx":1C9A
                  Style           =   1  'Graphical
                  TabIndex        =   270
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdServicoNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaPedido.frx":2564
                  Style           =   1  'Graphical
                  TabIndex        =   271
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdServicoLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaPedido.frx":2E2E
                  Style           =   1  'Graphical
                  TabIndex        =   272
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin MSComctlLib.Slider CmdServicoScroll 
                  Height          =   1335
                  Left            =   450
                  TabIndex        =   273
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
         Begin VB.Frame FraComissaoPrincipal 
            Caption         =   "FraComissaoPrincipal"
            Height          =   3800
            Left            =   -74850
            TabIndex        =   220
            Tag             =   "TabSize"
            Top             =   750
            Width           =   10500
            Begin VB.TextBox TxtComissaoCalcular 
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
               Left            =   2625
               MaxLength       =   1
               TabIndex        =   307
               ToolTipText     =   "(R) Comissão foi calculado de acordo com a Regra de Produtos x Clientes"
               Top             =   3120
               Width           =   270
            End
            Begin VB.Frame FraComissao 
               Caption         =   "FraComissao"
               Height          =   2800
               Left            =   100
               TabIndex        =   221
               Top             =   150
               Width           =   10300
               Begin VB.HScrollBar ScrollComissao 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2130
                  Max             =   6010
                  Min             =   60
                  SmallChange     =   600
                  TabIndex        =   225
                  Top             =   2340
                  Value           =   100
                  Width           =   7995
               End
               Begin VB.Frame FraComissaoBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   222
                  Top             =   2300
                  Width           =   950
                  Begin Threed.SSCommand CmdComissao 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   223
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaPedido.frx":36F8
                  End
                  Begin Threed.SSCommand CmdComissao 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   224
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaPedido.frx":3A12
                  End
               End
               Begin VB.Frame FraComissaoBase 
                  Caption         =   "FraComissaoBase"
                  Height          =   2100
                  Left            =   500
                  TabIndex        =   226
                  Top             =   120
                  Width           =   9600
                  Begin VB.Frame FraComissaoNavega 
                     Caption         =   "FraComissaoNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   227
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridComissao 
                        Bindings        =   "FrmVendaPedido.frx":3B6C
                        Height          =   1420
                        Left            =   60
                        TabIndex        =   228
                        Tag             =   "Grid"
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
                           DataField       =   "Comissao"
                           Caption         =   "Comissão"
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
                        BeginProperty Column03 
                           DataField       =   "TotalVenda"
                           Caption         =   "Total da Venda"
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
                           DataField       =   "Total"
                           Caption         =   "Total Comissão"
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
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column01 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   3600
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   750,047
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1200,189
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1200,189
                           EndProperty
                        EndProperty
                     End
                  End
                  Begin VB.Frame FraComissaoDados 
                     Caption         =   "                                                                                           FraComissaoDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   229
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridComissao 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   4
                        Left            =   1500
                        Locked          =   -1  'True
                        TabIndex        =   234
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridComissao 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   1215
                        Locked          =   -1  'True
                        TabIndex        =   233
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridComissao 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   930
                        TabIndex        =   232
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridComissao 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   645
                        Locked          =   -1  'True
                        TabIndex        =   231
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridComissao 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        TabIndex        =   230
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                  End
               End
               Begin VB.CommandButton CmdComissaoFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaPedido.frx":3B87
                  Style           =   1  'Graphical
                  TabIndex        =   235
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdComissaoPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaPedido.frx":4451
                  Style           =   1  'Graphical
                  TabIndex        =   236
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdComissaoNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaPedido.frx":4D1B
                  Style           =   1  'Graphical
                  TabIndex        =   237
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdComissaoLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaPedido.frx":55E5
                  Style           =   1  'Graphical
                  TabIndex        =   238
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
            End
            Begin Threed.SSCommand CmdInstrucaoComissao 
               Height          =   450
               Left            =   3180
               TabIndex        =   312
               ToolTipText     =   "Instruções do Calculo de Comissão"
               Top             =   3060
               Width           =   465
               _Version        =   65536
               _ExtentX        =   820
               _ExtentY        =   794
               _StockProps     =   78
               BevelWidth      =   1
               AutoSize        =   1
               Picture         =   "FrmVendaPedido.frx":5EAF
            End
            Begin VB.Label Label25 
               AutoSize        =   -1  'True
               Caption         =   "%Comissão Padrão :"
               Height          =   210
               Left            =   4005
               TabIndex        =   239
               Top             =   3000
               Width           =   1500
            End
            Begin VB.Label LblComissaoPadrao 
               Alignment       =   1  'Right Justify
               BackColor       =   &H80000018&
               BorderStyle     =   1  'Fixed Single
               ForeColor       =   &H80000017&
               Height          =   255
               Left            =   4000
               TabIndex        =   240
               Top             =   3200
               Width           =   1500
            End
            Begin VB.Label Label22 
               AutoSize        =   -1  'True
               Caption         =   "Calcular Automaticamente :"
               Height          =   210
               Left            =   270
               TabIndex        =   306
               Top             =   3120
               Width           =   1965
            End
            Begin VB.Label LblTotalComissao 
               Alignment       =   1  'Right Justify
               BackColor       =   &H80000018&
               BorderStyle     =   1  'Fixed Single
               ForeColor       =   &H80000017&
               Height          =   255
               Left            =   8000
               TabIndex        =   244
               Top             =   3200
               Width           =   1500
            End
            Begin VB.Label Label21 
               AutoSize        =   -1  'True
               Caption         =   "Total da Comissão :"
               Height          =   210
               Left            =   7995
               TabIndex        =   243
               Top             =   3000
               Width           =   1410
            End
            Begin VB.Label LblTotalVenda 
               Alignment       =   1  'Right Justify
               BackColor       =   &H80000018&
               BorderStyle     =   1  'Fixed Single
               ForeColor       =   &H80000017&
               Height          =   255
               Left            =   6000
               TabIndex        =   242
               Top             =   3200
               Width           =   1500
            End
            Begin VB.Label Label15 
               AutoSize        =   -1  'True
               Caption         =   "Total da Venda :"
               Height          =   210
               Left            =   6000
               TabIndex        =   241
               Top             =   3000
               Width           =   1185
            End
         End
         Begin VB.Frame FraFiscaisPrincipal 
            Caption         =   "FraFiscaisPrincipal"
            Height          =   3800
            Left            =   -74850
            TabIndex        =   194
            Tag             =   "TabSize"
            Top             =   750
            Width           =   10500
            Begin VB.TextBox TxtRegFiscal 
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
               ForeColor       =   &H000000C0&
               Height          =   315
               Left            =   9090
               Locked          =   -1  'True
               MaxLength       =   10
               TabIndex        =   313
               Tag             =   "5"
               Top             =   3300
               Width           =   1170
            End
            Begin VB.Frame Frame3 
               Enabled         =   0   'False
               Height          =   465
               Left            =   90
               TabIndex        =   299
               Top             =   3000
               Width           =   5805
               Begin VB.CheckBox ChkAliquotaPadrao 
                  Caption         =   "Aliquota Padrão "
                  Height          =   255
                  Left            =   4260
                  TabIndex        =   303
                  Top             =   150
                  Width           =   1450
               End
               Begin VB.CheckBox ChkFisJur 
                  Caption         =   "Pessoa Física"
                  Height          =   255
                  Left            =   2880
                  TabIndex        =   302
                  Top             =   150
                  Width           =   1605
               End
               Begin VB.CheckBox ChkMicroEmpresa 
                  Caption         =   "Micro Empresa"
                  Height          =   255
                  Left            =   1470
                  TabIndex        =   301
                  Top             =   150
                  Width           =   1605
               End
               Begin VB.CheckBox ChkOrgaoPublico 
                  Caption         =   "Orgão Publico"
                  Height          =   255
                  Left            =   90
                  TabIndex        =   300
                  Top             =   150
                  Width           =   1605
               End
            End
            Begin VB.Frame FraFiscais 
               Caption         =   "FraFiscais"
               Height          =   2800
               Left            =   100
               TabIndex        =   195
               Top             =   150
               Width           =   10300
               Begin VB.Frame FraFiscaisBase 
                  Caption         =   "FraFiscaisBase"
                  Height          =   2100
                  Left            =   500
                  TabIndex        =   200
                  Top             =   120
                  Width           =   9600
                  Begin VB.Frame FraFiscaisNavega 
                     Caption         =   "FraFiscaisNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   201
                     Top             =   150
                     Width           =   15000
                     Begin MSDataGridLib.DataGrid DBGridFiscais 
                        Bindings        =   "FrmVendaPedido.frx":61C9
                        Height          =   1420
                        Left            =   60
                        TabIndex        =   202
                        Tag             =   "Grid"
                        Top             =   250
                        Width           =   14000
                        _ExtentX        =   24686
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
                        ColumnCount     =   15
                        BeginProperty Column00 
                           DataField       =   "TIPOMOVIMENTO"
                           Caption         =   "TpMov"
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
                           DataField       =   "CFOP"
                           Caption         =   "CFOP"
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
                           DataField       =   "ALIQUOTA"
                           Caption         =   "Aliquota"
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
                        BeginProperty Column03 
                           DataField       =   "DECRETO"
                           Caption         =   "Decreto"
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
                           DataField       =   "ICMSBASE"
                           Caption         =   "ICMS-Base"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column05 
                           DataField       =   "ICMSST"
                           Caption         =   "ICMS-S.TRIB"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column06 
                           DataField       =   "ICMSISENTO"
                           Caption         =   "ICMS-Isento"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column07 
                           DataField       =   "ICMSOUTRAS"
                           Caption         =   "ICMS-Outras"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column08 
                           DataField       =   "IPIBASE"
                           Caption         =   "IPI-Base"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column09 
                           DataField       =   "IPIISENTO"
                           Caption         =   "IPI-Isento"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column10 
                           DataField       =   "IPIOUTRAS"
                           Caption         =   "IPI-Outras"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column11 
                           DataField       =   "IPICREDITO"
                           Caption         =   "IPI-Crédito"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column12 
                           DataField       =   "VRCONTABIL"
                           Caption         =   "Vr.Contabil"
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
                        BeginProperty Column13 
                           DataField       =   "VrIcmsSt"
                           Caption         =   "Vr.ICMS ST"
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
                        BeginProperty Column14 
                           DataField       =   "VrIcmsTrib"
                           Caption         =   "Vr.Icms.Trib."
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
                              ColumnWidth     =   599,811
                           EndProperty
                           BeginProperty Column01 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   599,811
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   645,165
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   645,165
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column05 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column06 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column07 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column08 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column09 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column10 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column11 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column12 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column13 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column14 
                              Alignment       =   1
                           EndProperty
                        EndProperty
                     End
                  End
                  Begin VB.Frame FraFiscaisDados 
                     Caption         =   "                                                                                                       FraFiscaisDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   203
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   11
                        Left            =   3630
                        TabIndex        =   215
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   6
                        Left            =   2070
                        TabIndex        =   210
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   5
                        Left            =   1800
                        TabIndex        =   209
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   930
                        TabIndex        =   206
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   660
                        TabIndex        =   205
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   4
                        Left            =   1500
                        TabIndex        =   208
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   1200
                        TabIndex        =   207
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        TabIndex        =   204
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   8
                        Left            =   2640
                        TabIndex        =   212
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   7
                        Left            =   2370
                        TabIndex        =   211
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   9
                        Left            =   2970
                        TabIndex        =   213
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   10
                        Left            =   3300
                        TabIndex        =   214
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   315
                     End
                  End
               End
               Begin VB.Frame FraFiscaisBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   196
                  Top             =   2300
                  Width           =   950
                  Begin Threed.SSCommand CmdFiscais 
                     Height          =   300
                     Index           =   55
                     Left            =   0
                     TabIndex        =   290
                     Top             =   5800
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaPedido.frx":61E3
                  End
                  Begin Threed.SSCommand CmdFiscais 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   198
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaPedido.frx":64FD
                  End
                  Begin Threed.SSCommand CmdFiscais 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   197
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaPedido.frx":6657
                  End
               End
               Begin VB.HScrollBar ScrollFiscais 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2130
                  Max             =   6010
                  Min             =   60
                  SmallChange     =   600
                  TabIndex        =   199
                  Top             =   2340
                  Value           =   100
                  Width           =   7995
               End
               Begin VB.CommandButton CmdFiscaisLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaPedido.frx":6971
                  Style           =   1  'Graphical
                  TabIndex        =   219
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdFiscaisNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaPedido.frx":723B
                  Style           =   1  'Graphical
                  TabIndex        =   218
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdFiscaisPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaPedido.frx":7B05
                  Style           =   1  'Graphical
                  TabIndex        =   217
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdFiscaisFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaPedido.frx":83CF
                  Style           =   1  'Graphical
                  TabIndex        =   216
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
            End
            Begin VB.TextBox TxtFiscaisCalcular 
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
               Left            =   7710
               MaxLength       =   1
               TabIndex        =   305
               Top             =   3150
               Width           =   270
            End
            Begin VB.Label Label31 
               Alignment       =   2  'Center
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Registro Fiscal "
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000FF&
               Height          =   225
               Left            =   9090
               TabIndex        =   314
               Tag             =   "5"
               Top             =   3060
               Width           =   1170
            End
            Begin VB.Label LblCalcularFiscais 
               Caption         =   "Calcular Automaticamente :"
               Height          =   405
               Left            =   6240
               TabIndex        =   304
               Top             =   3060
               Width           =   1620
            End
         End
         Begin Threed.SSFrame FraObservacaoTab 
            DragMode        =   1  'Automatic
            Height          =   3800
            Left            =   -74850
            TabIndex        =   167
            Tag             =   "TabSize"
            Top             =   750
            Width           =   10500
            _Version        =   65536
            _ExtentX        =   18521
            _ExtentY        =   6703
            _StockProps     =   14
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Begin VB.TextBox TxtComplemento 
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
               Left            =   10080
               Locked          =   -1  'True
               MaxLength       =   1
               TabIndex        =   309
               ToolTipText     =   "Quando marcardo será possivel digitar Valores de Base de Icms,IPI e Icms-ST"
               Top             =   3120
               Width           =   270
            End
            Begin VB.TextBox TxtDescricaoComplementarOk 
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
               Left            =   2790
               Locked          =   -1  'True
               MaxLength       =   1
               TabIndex        =   171
               ToolTipText     =   "Quando marcardo será possivel digitar Valores de Base de Icms,IPI e Icms-ST"
               Top             =   1740
               Width           =   270
            End
            Begin VB.TextBox TxtDescricaoComplementar 
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1770
               Left            =   3260
               MaxLength       =   2048
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   172
               Tag             =   "3"
               ToolTipText     =   "[Shift] + [Enter] para Pular de Linha"
               Top             =   1650
               Width           =   5175
            End
            Begin VB.Frame Frame2 
               Height          =   2925
               Left            =   8500
               TabIndex        =   173
               Top             =   90
               Width           =   1900
               Begin VB.TextBox TxtEstoqueOk 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   1550
                  Locked          =   -1  'True
                  MaxLength       =   1
                  TabIndex        =   183
                  Top             =   1350
                  Width           =   270
               End
               Begin VB.TextBox TxtBoletoOk 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   1550
                  Locked          =   -1  'True
                  MaxLength       =   2
                  TabIndex        =   189
                  Top             =   2250
                  Width           =   290
               End
               Begin VB.TextBox TxtCanceladoOk 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H000000C0&
                  Height          =   285
                  Left            =   1550
                  Locked          =   -1  'True
                  MaxLength       =   2
                  TabIndex        =   191
                  Top             =   2550
                  Width           =   290
               End
               Begin VB.TextBox TxtDuplicataOk 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   1550
                  Locked          =   -1  'True
                  MaxLength       =   2
                  TabIndex        =   187
                  Top             =   1935
                  Width           =   290
               End
               Begin VB.TextBox TxtEmitidoOk 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   1550
                  Locked          =   -1  'True
                  MaxLength       =   2
                  TabIndex        =   177
                  Top             =   465
                  Width           =   290
               End
               Begin VB.TextBox TxtReceberOk 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   1550
                  Locked          =   -1  'True
                  MaxLength       =   1
                  TabIndex        =   185
                  Top             =   1635
                  Width           =   270
               End
               Begin VB.TextBox TxtGemsOk 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   1550
                  Locked          =   -1  'True
                  MaxLength       =   1
                  TabIndex        =   181
                  Top             =   1065
                  Width           =   270
               End
               Begin VB.TextBox TxtFaturaOk 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   1550
                  Locked          =   -1  'True
                  MaxLength       =   1
                  TabIndex        =   179
                  Top             =   765
                  Width           =   270
               End
               Begin VB.TextBox TxtConferidoOk 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   1550
                  Locked          =   -1  'True
                  MaxLength       =   1
                  TabIndex        =   175
                  Top             =   165
                  Width           =   270
               End
               Begin VB.Label Label9 
                  AutoSize        =   -1  'True
                  Caption         =   "ESTOQUE :"
                  Height          =   210
                  Left            =   150
                  TabIndex        =   182
                  Top             =   1350
                  Width           =   810
               End
               Begin VB.Label Label16 
                  AutoSize        =   -1  'True
                  Caption         =   "BOLETO/CARNÊ  :"
                  Height          =   210
                  Left            =   150
                  TabIndex        =   188
                  Top             =   2250
                  Width           =   1320
               End
               Begin VB.Label Label13 
                  AutoSize        =   -1  'True
                  Caption         =   "CANCELADA  :"
                  ForeColor       =   &H00000080&
                  Height          =   210
                  Left            =   150
                  TabIndex        =   190
                  Top             =   2550
                  Width           =   1095
               End
               Begin VB.Label Label11 
                  AutoSize        =   -1  'True
                  Caption         =   "DUPLICATA  :"
                  Height          =   210
                  Left            =   150
                  TabIndex        =   186
                  Top             =   1935
                  Width           =   990
               End
               Begin VB.Label Label1 
                  AutoSize        =   -1  'True
                  Caption         =   "EMITIDO       :"
                  Height          =   210
                  Left            =   150
                  TabIndex        =   176
                  Top             =   465
                  Width           =   945
               End
               Begin VB.Label Label8 
                  AutoSize        =   -1  'True
                  Caption         =   "RECEBER     :"
                  Height          =   210
                  Left            =   150
                  TabIndex        =   184
                  Top             =   1635
                  Width           =   960
               End
               Begin VB.Label Label10 
                  AutoSize        =   -1  'True
                  Caption         =   "GEMS ESTOQUE :"
                  Height          =   210
                  Left            =   150
                  TabIndex        =   180
                  Top             =   1065
                  Width           =   1290
               End
               Begin VB.Label TxtFaturasOk 
                  AutoSize        =   -1  'True
                  Caption         =   "FATURAS     :"
                  Height          =   210
                  Left            =   150
                  TabIndex        =   178
                  Top             =   765
                  Width           =   1005
               End
               Begin VB.Label Label2 
                  AutoSize        =   -1  'True
                  Caption         =   "CONFERIDO :"
                  Height          =   210
                  Index           =   3
                  Left            =   150
                  TabIndex        =   174
                  Top             =   165
                  Width           =   960
               End
            End
            Begin VB.TextBox TxtObservacao 
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1500
               Left            =   1800
               MaxLength       =   255
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   169
               Tag             =   "3"
               ToolTipText     =   "[Shift] + [Enter] para Pular de Linha"
               Top             =   150
               Width           =   6630
            End
            Begin Threed.SSCommand CmBuscarProduto 
               Height          =   750
               Left            =   540
               TabIndex        =   193
               ToolTipText     =   "Buscar Descrição do Produto"
               Top             =   2730
               Width           =   2280
               _Version        =   65536
               _ExtentX        =   4022
               _ExtentY        =   1323
               _StockProps     =   78
               Caption         =   "Buscar a Descrição do 1o.Produto"
               ForeColor       =   192
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelWidth      =   1
               Picture         =   "FrmVendaPedido.frx":8C99
            End
            Begin VB.Label Label2 
               Alignment       =   2  'Center
               Caption         =   "&NF Complementar de Icms/Ipi :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C00000&
               Height          =   450
               Index           =   7
               Left            =   8610
               TabIndex        =   310
               Top             =   3090
               Width           =   1305
            End
            Begin VB.Label Label2 
               Alignment       =   2  'Center
               Caption         =   "A DESCRIÇÃO COMPLEMENTAR SAIRÁ NO LUGAR DA DESCRIÇÃO DO 1o.PRODUTO DA NF"
               ForeColor       =   &H000000FF&
               Height          =   690
               Index           =   5
               Left            =   360
               TabIndex        =   192
               Top             =   2070
               Width           =   2640
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "Descrição Complementar :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   4
               Left            =   300
               TabIndex        =   170
               Top             =   1740
               Width           =   2310
            End
            Begin VB.Label LblObservacao 
               AutoSize        =   -1  'True
               Caption         =   "&Observações :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Left            =   300
               TabIndex        =   168
               Top             =   210
               Width           =   1245
            End
         End
         Begin VB.Frame FraParcelaTab 
            Caption         =   "FraParcelaTab"
            Height          =   3800
            Left            =   -74850
            TabIndex        =   131
            Tag             =   "TabSize"
            Top             =   750
            Width           =   10500
            Begin VB.TextBox TxtPrazoCalc 
               Height          =   315
               Left            =   1680
               MaxLength       =   30
               TabIndex        =   159
               Top             =   3210
               Width           =   2100
            End
            Begin VB.TextBox TxtDataBaseFatura 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   3780
               MaxLength       =   10
               TabIndex        =   160
               Top             =   3210
               Width           =   1335
            End
            Begin VB.TextBox TxtFormaPgto 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   6950
               MaxLength       =   2
               TabIndex        =   162
               Tag             =   "2"
               Top             =   2940
               Width           =   450
            End
            Begin VB.TextBox TxtParcelaCalcular 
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
               Left            =   2340
               MaxLength       =   1
               TabIndex        =   298
               ToolTipText     =   "Calcular Base Prazo"
               Top             =   2910
               Width           =   270
            End
            Begin VB.TextBox TxtLocal 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   6950
               MaxLength       =   2
               TabIndex        =   165
               Tag             =   "2"
               ToolTipText     =   "Digite o Código do Local ou (EE-Para a Empresa ou CC-Para Assumir o Local do Cadastro do Cliente)"
               Top             =   3250
               Width           =   450
            End
            Begin VB.Frame FraParcela 
               Caption         =   "FraParcela"
               Height          =   2800
               Left            =   120
               TabIndex        =   132
               Top             =   120
               Width           =   10300
               Begin VB.CommandButton CmdParcelaLast 
                  Height          =   300
                  Left            =   120
                  Picture         =   "FrmVendaPedido.frx":8FB3
                  Style           =   1  'Graphical
                  TabIndex        =   156
                  Top             =   1500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdParcelaNext 
                  Height          =   300
                  Left            =   120
                  Picture         =   "FrmVendaPedido.frx":987D
                  Style           =   1  'Graphical
                  TabIndex        =   155
                  Top             =   1200
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdParcelaPrevious 
                  Height          =   300
                  Left            =   120
                  Picture         =   "FrmVendaPedido.frx":A147
                  Style           =   1  'Graphical
                  TabIndex        =   154
                  Top             =   900
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdParcelaFirst 
                  Height          =   300
                  Left            =   120
                  Picture         =   "FrmVendaPedido.frx":AA11
                  Style           =   1  'Graphical
                  TabIndex        =   153
                  Top             =   600
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.Frame FraParcelaBase 
                  Caption         =   "FraParcelaBase"
                  Height          =   2100
                  Left            =   510
                  TabIndex        =   139
                  Top             =   150
                  Width           =   9600
                  Begin VB.Frame FraParcelaDados 
                     Caption         =   "                                                                                           FraParcelaDados"
                     Height          =   465
                     Left            =   240
                     TabIndex        =   142
                     Top             =   1440
                     Width           =   13300
                     Begin VB.TextBox TxtGridParcela 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   9
                        Left            =   2700
                        TabIndex        =   151
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridParcela 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   8
                        Left            =   3000
                        TabIndex        =   152
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridParcela 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   7
                        Left            =   2400
                        TabIndex        =   150
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridParcela 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   6
                        Left            =   2100
                        TabIndex        =   149
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridParcela 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   5
                        Left            =   1800
                        TabIndex        =   148
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridParcela 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   930
                        TabIndex        =   145
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridParcela 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   660
                        TabIndex        =   144
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridParcela 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   4
                        Left            =   1500
                        TabIndex        =   147
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridParcela 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   1200
                        TabIndex        =   146
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridParcela 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        TabIndex        =   143
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                  End
                  Begin VB.Frame FraParcelaNavega 
                     Caption         =   "FraParcelaNavega"
                     BeginProperty Font 
                        Name            =   "Arial"
                        Size            =   8.25
                        Charset         =   178
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     Height          =   1215
                     Left            =   90
                     TabIndex        =   140
                     Top             =   270
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridParcela 
                        Bindings        =   "FrmVendaPedido.frx":B2DB
                        Height          =   1266
                        Left            =   60
                        TabIndex        =   141
                        Tag             =   "Grid"
                        Top             =   270
                        Width           =   13200
                        _ExtentX        =   23283
                        _ExtentY        =   2223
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
                        ColumnCount     =   10
                        BeginProperty Column00 
                           DataField       =   "ORDEM"
                           Caption         =   "Ordem"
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
                           DataField       =   "VENCIMENTO"
                           Caption         =   "Vencimento"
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
                        BeginProperty Column02 
                           DataField       =   "VALOR"
                           Caption         =   "Valor"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column03 
                           DataField       =   "DESCONTODATA"
                           Caption         =   "Desc.Data"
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
                        BeginProperty Column04 
                           DataField       =   "DESCONTOVALOR"
                           Caption         =   "Desc.Valor"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column05 
                           DataField       =   "EMPRESA"
                           Caption         =   "Empresa"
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
                        BeginProperty Column06 
                           DataField       =   "BOLETO"
                           Caption         =   "Boleto"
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
                        BeginProperty Column07 
                           DataField       =   "DUPLICATA"
                           Caption         =   "Duplicata"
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
                        BeginProperty Column08 
                           DataField       =   "Local"
                           Caption         =   "Local"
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
                        BeginProperty Column09 
                           DataField       =   "LocalNome"
                           Caption         =   "Local Nome"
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
                              ColumnWidth     =   555,024
                           EndProperty
                           BeginProperty Column01 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1049,953
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1500,095
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1110,047
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                           EndProperty
                           BeginProperty Column05 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   689,953
                           EndProperty
                           BeginProperty Column06 
                           EndProperty
                           BeginProperty Column07 
                           EndProperty
                           BeginProperty Column08 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   510,236
                           EndProperty
                           BeginProperty Column09 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   2505,26
                           EndProperty
                        EndProperty
                     End
                  End
               End
               Begin VB.Frame FraParcelaBotao 
                  Height          =   435
                  Left            =   990
                  TabIndex        =   133
                  Top             =   2280
                  Width           =   1300
                  Begin Threed.SSCommand CmdParcela 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   134
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaPedido.frx":B2F5
                  End
                  Begin Threed.SSCommand CmdParcela 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   135
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaPedido.frx":B60F
                  End
                  Begin Threed.SSCommand CmdParcela 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   136
                     ToolTipText     =   "Distribuir Descontos"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaPedido.frx":B769
                  End
                  Begin Threed.SSCommand CmdParcela 
                     Height          =   300
                     Index           =   3
                     Left            =   900
                     TabIndex        =   137
                     ToolTipText     =   "Calcular Base Prazo"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaPedido.frx":B8C3
                  End
               End
               Begin VB.HScrollBar ScrollParcela 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2460
                  Max             =   6010
                  Min             =   60
                  SmallChange     =   600
                  TabIndex        =   138
                  Top             =   2340
                  Value           =   100
                  Width           =   7665
               End
            End
            Begin VB.Label Label28 
               AutoSize        =   -1  'True
               Caption         =   "&Prazo Pgto :"
               Height          =   210
               Left            =   630
               TabIndex        =   158
               Top             =   3270
               Width           =   870
            End
            Begin VB.Label Label26 
               AutoSize        =   -1  'True
               Caption         =   "&Data Base Fatura"
               Height          =   210
               Left            =   3810
               TabIndex        =   157
               Top             =   3000
               Width           =   1260
            End
            Begin VB.Label Label27 
               AutoSize        =   -1  'True
               Caption         =   "&Forma de Venda:"
               Height          =   210
               Left            =   5490
               TabIndex        =   161
               Top             =   2955
               Width           =   1245
            End
            Begin VB.Label LblFormaPgtoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   7400
               TabIndex        =   163
               Top             =   2940
               Width           =   2450
            End
            Begin VB.Label LblParcelaCalcular 
               AutoSize        =   -1  'True
               Caption         =   "Calcular Automaticamente :"
               Height          =   210
               Left            =   270
               TabIndex        =   297
               Top             =   2955
               Width           =   1965
            End
            Begin VB.Label LblLocalDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   7400
               TabIndex        =   166
               Top             =   3250
               Width           =   2450
            End
            Begin VB.Label LblLocal 
               AutoSize        =   -1  'True
               Caption         =   "&Local de Cobrança:"
               Height          =   210
               Left            =   5490
               TabIndex        =   164
               Top             =   3270
               Width           =   1410
            End
         End
         Begin VB.Frame FraProdutoTab 
            Caption         =   "FraProdutoTab"
            Height          =   3800
            Left            =   -74850
            TabIndex        =   80
            Tag             =   "TabSize"
            Top             =   750
            Width           =   10500
            Begin VB.TextBox TxtPesoLiquido 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   6450
               MaxLength       =   16
               TabIndex        =   124
               Top             =   2950
               Width           =   1500
            End
            Begin VB.TextBox TxtPesoBruto 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   6450
               MaxLength       =   16
               TabIndex        =   126
               Top             =   3250
               Width           =   1500
            End
            Begin VB.TextBox TxtVolume 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   8800
               MaxLength       =   16
               TabIndex        =   128
               ToolTipText     =   "Informe zero para Sair na NF volumes de acordo com o cadastro de produtos"
               Top             =   2950
               Width           =   960
            End
            Begin VB.TextBox TxtNumero 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   9170
               MaxLength       =   10
               TabIndex        =   130
               Top             =   3250
               Width           =   600
            End
            Begin VB.TextBox TxtDescontoItem 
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
               Left            =   4620
               MaxLength       =   1
               TabIndex        =   121
               Top             =   2950
               Width           =   270
            End
            Begin VB.TextBox TxtFreteItem 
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
               Left            =   1800
               MaxLength       =   1
               TabIndex        =   119
               Top             =   2950
               Width           =   270
            End
            Begin VB.Frame FraProduto 
               Caption         =   "FraProduto"
               Height          =   2800
               Left            =   120
               TabIndex        =   81
               Top             =   120
               Width           =   10300
               Begin VB.CheckBox ChkUnitario 
                  Caption         =   "Unitário"
                  ForeColor       =   &H00000080&
                  Height          =   195
                  Left            =   60
                  TabIndex        =   113
                  ToolTipText     =   "Marque para digitar Unitário e Desmarque para Digitar Total do Produto"
                  Top             =   2340
                  Width           =   855
               End
               Begin VB.CommandButton CmdProdutoLast 
                  Height          =   300
                  Left            =   120
                  Picture         =   "FrmVendaPedido.frx":BBDD
                  Style           =   1  'Graphical
                  TabIndex        =   117
                  Top             =   1500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdProdutoNext 
                  Height          =   300
                  Left            =   120
                  Picture         =   "FrmVendaPedido.frx":C4A7
                  Style           =   1  'Graphical
                  TabIndex        =   116
                  Top             =   1200
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdProdutoPrevious 
                  Height          =   300
                  Left            =   120
                  Picture         =   "FrmVendaPedido.frx":CD71
                  Style           =   1  'Graphical
                  TabIndex        =   115
                  Top             =   900
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdProdutoFirst 
                  Height          =   300
                  Left            =   120
                  Picture         =   "FrmVendaPedido.frx":D63B
                  Style           =   1  'Graphical
                  TabIndex        =   114
                  Top             =   600
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.Frame FraProdutoBase 
                  Caption         =   "FraProdutoBase"
                  Height          =   2100
                  Left            =   510
                  TabIndex        =   88
                  Top             =   150
                  Width           =   9600
                  Begin VB.Frame FraProdutoDados 
                     Caption         =   "                                                                                                        FraProdutoDados"
                     Height          =   465
                     Left            =   240
                     TabIndex        =   91
                     Top             =   1440
                     Width           =   17300
                     Begin VB.TextBox TxtGridProduto 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   19
                        Left            =   4140
                        TabIndex        =   111
                        Tag             =   "NoResize"
                        ToolTipText     =   "Branquear para Sair OU Informe o Código de um produto não comercializavel quando o mesmo for diferente"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridProduto 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   20
                        Left            =   4350
                        Locked          =   -1  'True
                        MaxLength       =   40
                        TabIndex        =   112
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.Frame Frame1 
                        Caption         =   "Frame1"
                        Height          =   30
                        Left            =   150
                        TabIndex        =   308
                        Top             =   90
                        Width           =   30
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   18
                        Left            =   3920
                        TabIndex        =   110
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   16
                        Left            =   3490
                        TabIndex        =   108
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   17
                        Left            =   3705
                        TabIndex        =   109
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   15
                        Left            =   3275
                        Locked          =   -1  'True
                        TabIndex        =   107
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   14
                        Left            =   3060
                        Locked          =   -1  'True
                        TabIndex        =   106
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   13
                        Left            =   2845
                        TabIndex        =   105
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   12
                        Left            =   2630
                        Locked          =   -1  'True
                        TabIndex        =   104
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   10
                        Left            =   2200
                        TabIndex        =   102
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   11
                        Left            =   2415
                        TabIndex        =   103
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridProduto 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   2
                        Left            =   480
                        MaxLength       =   2
                        TabIndex        =   94
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridProduto 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   1
                        Left            =   265
                        MaxLength       =   40
                        TabIndex        =   93
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   9
                        Left            =   1985
                        TabIndex        =   101
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   8
                        Left            =   1770
                        TabIndex        =   100
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   7
                        Left            =   1555
                        TabIndex        =   99
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   6
                        Left            =   1340
                        TabIndex        =   98
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   5
                        Left            =   1125
                        TabIndex        =   97
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   4
                        Left            =   910
                        TabIndex        =   96
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   3
                        Left            =   695
                        TabIndex        =   95
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridProduto 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   0
                        Left            =   50
                        TabIndex        =   92
                        Tag             =   "NoResize"
                        ToolTipText     =   "Branquear para Sair"
                        Top             =   0
                        Width           =   200
                     End
                  End
                  Begin VB.Frame FraProdutoNavega 
                     Caption         =   "FraProdutoNavega"
                     Height          =   1245
                     Left            =   150
                     TabIndex        =   89
                     Top             =   240
                     Width           =   27000
                     Begin MSDataGridLib.DataGrid DBGridProduto 
                        Bindings        =   "FrmVendaPedido.frx":DF05
                        Height          =   1266
                        Left            =   60
                        TabIndex        =   90
                        Tag             =   "Grid"
                        Top             =   270
                        Width           =   26500
                        _ExtentX        =   46752
                        _ExtentY        =   2223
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
                        ColumnCount     =   21
                        BeginProperty Column00 
                           DataField       =   "PRODUTO"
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
                           DataField       =   "NOME"
                           Caption         =   "Decreto-Nome"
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
                           DataField       =   "UNIDADE"
                           Caption         =   "Un"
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
                           DataField       =   "QUANTIDADE"
                           Caption         =   "Quantidade"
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
                        BeginProperty Column04 
                           DataField       =   "UNITARIO"
                           Caption         =   "Unitário"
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
                        BeginProperty Column05 
                           DataField       =   "TOTAL"
                           Caption         =   "Total"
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
                        BeginProperty Column06 
                           DataField       =   "IPI"
                           Caption         =   "% IPI"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,000000"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column07 
                           DataField       =   "ICMS"
                           Caption         =   "% Icms"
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
                        BeginProperty Column08 
                           DataField       =   "SEGFRETE"
                           Caption         =   "Vr.Frete Total"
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
                        BeginProperty Column09 
                           DataField       =   "DESCONTO"
                           Caption         =   "Vr.Desc.Total"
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
                        BeginProperty Column10 
                           DataField       =   "BASEIPI"
                           Caption         =   "Base IPI"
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
                        BeginProperty Column11 
                           DataField       =   "BASEICMS"
                           Caption         =   "Base Icms"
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
                        BeginProperty Column12 
                           DataField       =   "REDUCAO"
                           Caption         =   "Red.ICMS"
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
                        BeginProperty Column13 
                           DataField       =   "VOLUME"
                           Caption         =   "Volume"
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
                        BeginProperty Column14 
                           DataField       =   "VENDA"
                           Caption         =   "Venda"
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
                        BeginProperty Column15 
                           DataField       =   "CUSTO"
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
                        BeginProperty Column16 
                           DataField       =   "BaseST"
                           Caption         =   "Base ST"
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
                        BeginProperty Column17 
                           DataField       =   "ValorST"
                           Caption         =   "Valor ST"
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
                        BeginProperty Column18 
                           DataField       =   "ValorIpi"
                           Caption         =   "Valor Ipi"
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
                        BeginProperty Column19 
                           DataField       =   "CodOficial"
                           Caption         =   "Cod.Auxiliar"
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
                        BeginProperty Column20 
                           DataField       =   "NomeCodOficial"
                           Caption         =   "Nome do Cod.Auxiliar"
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
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column01 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   4500,284
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   345,26
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   959,811
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1035,213
                           EndProperty
                           BeginProperty Column05 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1035,213
                           EndProperty
                           BeginProperty Column06 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   900,284
                           EndProperty
                           BeginProperty Column07 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   599,811
                           EndProperty
                           BeginProperty Column08 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   900,284
                           EndProperty
                           BeginProperty Column09 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   929,764
                           EndProperty
                           BeginProperty Column10 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1035,213
                           EndProperty
                           BeginProperty Column11 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1035,213
                           EndProperty
                           BeginProperty Column12 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column13 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column14 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   959,811
                           EndProperty
                           BeginProperty Column15 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   959,811
                           EndProperty
                           BeginProperty Column16 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1035,213
                           EndProperty
                           BeginProperty Column17 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1035,213
                           EndProperty
                           BeginProperty Column18 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1035,213
                           EndProperty
                           BeginProperty Column19 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column20 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   3495,118
                           EndProperty
                        EndProperty
                     End
                  End
               End
               Begin VB.Frame FraProdutoBotao 
                  Height          =   435
                  Left            =   1000
                  TabIndex        =   82
                  Top             =   2280
                  Width           =   1300
                  Begin Threed.SSCommand CmdProduto 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   83
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaPedido.frx":DF1F
                  End
                  Begin Threed.SSCommand CmdProduto 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   84
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaPedido.frx":E239
                  End
                  Begin Threed.SSCommand CmdProduto 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   85
                     ToolTipText     =   "AJUSTAR ICMS/IPI"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     Caption         =   "Icms"
                     ForeColor       =   255
                     BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                        Name            =   "Small Fonts"
                        Size            =   6
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     BevelWidth      =   1
                     Picture         =   "FrmVendaPedido.frx":E393
                  End
                  Begin Threed.SSCommand CmdProduto 
                     Height          =   300
                     Index           =   3
                     Left            =   900
                     TabIndex        =   86
                     ToolTipText     =   "COMPOSIÇÃO DO PRODUTO"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     ForeColor       =   255
                     BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                        Name            =   "Small Fonts"
                        Size            =   6
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     BevelWidth      =   1
                     Picture         =   "FrmVendaPedido.frx":E3AF
                  End
               End
               Begin VB.HScrollBar ScrollProduto 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2330
                  Max             =   6010
                  Min             =   60
                  SmallChange     =   600
                  TabIndex        =   87
                  Top             =   2340
                  Value           =   100
                  Width           =   7795
               End
            End
            Begin Threed.SSCommand CmdZerar 
               Height          =   285
               Left            =   5050
               TabIndex        =   122
               ToolTipText     =   "Zerar Todos os Fretes/Desp.Acessorias e Descontos  quando desconto por item estiver [X]"
               Top             =   2950
               Width           =   315
               _Version        =   65536
               _ExtentX        =   556
               _ExtentY        =   503
               _StockProps     =   78
               BevelWidth      =   1
               AutoSize        =   1
               Picture         =   "FrmVendaPedido.frx":E949
            End
            Begin Threed.SSCommand CmdRelac 
               Height          =   615
               Left            =   9810
               TabIndex        =   311
               ToolTipText     =   "Verificar produtos relacionados a serem oferecidos ao cliente"
               Top             =   2980
               Width           =   645
               _Version        =   65536
               _ExtentX        =   1138
               _ExtentY        =   1085
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmVendaPedido.frx":EEE3
            End
            Begin VB.Label Label17 
               AutoSize        =   -1  'True
               Caption         =   "&Peso Líquido:"
               Height          =   210
               Left            =   5445
               TabIndex        =   123
               Top             =   2955
               Width           =   960
            End
            Begin VB.Label Label19 
               AutoSize        =   -1  'True
               Caption         =   "&Peso Bruto :"
               Height          =   210
               Left            =   5445
               TabIndex        =   125
               Top             =   3255
               Width           =   885
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "&Volumes :"
               Height          =   210
               Left            =   8055
               TabIndex        =   127
               Top             =   2955
               Width           =   720
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               Caption         =   "&Número :"
               Height          =   210
               Left            =   8055
               TabIndex        =   129
               Top             =   3255
               Width           =   645
            End
            Begin VB.Label LblDescontoItem 
               AutoSize        =   -1  'True
               Caption         =   "Desconto por Item :"
               Height          =   210
               Left            =   3180
               TabIndex        =   120
               Top             =   2955
               Width           =   1395
            End
            Begin VB.Label LblFreteItem 
               AutoSize        =   -1  'True
               Caption         =   "Frete por Item  :"
               Height          =   210
               Left            =   270
               TabIndex        =   118
               Top             =   2955
               Width           =   1125
            End
         End
         Begin VB.Frame FraCadastroTab 
            Height          =   3800
            Left            =   150
            TabIndex        =   3
            Tag             =   "TabSize"
            Top             =   750
            Width           =   10500
            Begin VB.TextBox TxtBaseIcmsDevSt 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   3600
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   56
               ToolTipText     =   "Valor da Base do Icms ST quando calculado na emissão da NF de Devolução"
               Top             =   2580
               Width           =   1450
            End
            Begin VB.TextBox TxtIcmsDevSt 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   6300
               MaxLength       =   16
               TabIndex        =   58
               ToolTipText     =   "Valor do Icms ST quando calculado na emissão da NF de Devolução"
               Top             =   2580
               Width           =   1450
            End
            Begin VB.TextBox TxtVrIss 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   8900
               MaxLength       =   16
               TabIndex        =   79
               Top             =   3240
               Width           =   1500
            End
            Begin VB.TextBox TxtVrServicos 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   8900
               MaxLength       =   16
               TabIndex        =   77
               Top             =   2940
               Width           =   1500
            End
            Begin VB.TextBox TxtValorGlobal 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   8900
               MaxLength       =   16
               TabIndex        =   76
               Top             =   2610
               Width           =   1500
            End
            Begin VB.TextBox TxtDocVinculo 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   4900
               MaxLength       =   10
               TabIndex        =   22
               Top             =   780
               Width           =   1100
            End
            Begin VB.TextBox TxtIcmsSt 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   6300
               MaxLength       =   16
               TabIndex        =   54
               Top             =   2300
               Width           =   1450
            End
            Begin VB.TextBox TxtComissao 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   7100
               MaxLength       =   16
               TabIndex        =   24
               ToolTipText     =   "Informe zero para Sair na NF volumes de acordo com o cadastro de produtos"
               Top             =   800
               Width           =   1000
            End
            Begin VB.TextBox TxtCondicao 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   8940
               MaxLength       =   4
               TabIndex        =   17
               Top             =   500
               Width           =   390
            End
            Begin VB.TextBox TxtDespAces 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1170
               MaxLength       =   16
               TabIndex        =   40
               Top             =   2000
               Width           =   1450
            End
            Begin VB.TextBox TxtContabilCalcular 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1170
               MaxLength       =   1
               TabIndex        =   296
               Top             =   3430
               Width           =   270
            End
            Begin VB.TextBox TxtOutrosDescontos 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   8900
               MaxLength       =   16
               TabIndex        =   60
               Top             =   1700
               Width           =   1500
            End
            Begin VB.TextBox TxtBaseIcmsSt 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   3600
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   52
               Top             =   2300
               Width           =   1450
            End
            Begin VB.TextBox TxtNota 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   5520
               MaxLength       =   6
               TabIndex        =   73
               Top             =   3430
               Width           =   990
            End
            Begin VB.TextBox TxtSerie 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   6510
               MaxLength       =   3
               TabIndex        =   74
               Top             =   3430
               Width           =   500
            End
            Begin VB.TextBox TxtFrete 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   10050
               MaxLength       =   10
               TabIndex        =   36
               Top             =   1400
               Width           =   320
            End
            Begin VB.TextBox TxtAssociado 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1170
               MaxLength       =   4
               TabIndex        =   33
               Top             =   1400
               Width           =   1000
            End
            Begin VB.TextBox TxtPlaca 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   9360
               MaxLength       =   10
               TabIndex        =   31
               Top             =   1110
               Width           =   1000
            End
            Begin VB.TextBox TxtCfop 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   6990
               MaxLength       =   4
               TabIndex        =   69
               Top             =   2900
               Width           =   600
            End
            Begin VB.TextBox TxtEntSai 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   10035
               MaxLength       =   1
               TabIndex        =   26
               Top             =   800
               Width           =   330
            End
            Begin VB.TextBox TxtTipoMovimento 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1170
               MaxLength       =   3
               TabIndex        =   66
               Top             =   2900
               Width           =   580
            End
            Begin VB.TextBox TxtValorContabil 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   8900
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   62
               Top             =   2000
               Width           =   1500
            End
            Begin VB.TextBox TxtBaseIpi 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   3600
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   48
               Top             =   2000
               Width           =   1450
            End
            Begin VB.TextBox TxtIcms 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   6300
               MaxLength       =   16
               TabIndex        =   46
               Top             =   1700
               Width           =   1450
            End
            Begin VB.TextBox TxtSegFrete 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1170
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   38
               Top             =   1700
               Width           =   1450
            End
            Begin VB.TextBox TxtDesconto 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1170
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   42
               Top             =   2300
               Width           =   1450
            End
            Begin VB.TextBox TxtIpi 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   6300
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   50
               Top             =   2000
               Width           =   1450
            End
            Begin VB.TextBox TxtBaseIcms 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   3600
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   44
               Top             =   1700
               Width           =   1450
            End
            Begin VB.TextBox TxtValorTotal 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   8900
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   64
               Top             =   2300
               Width           =   1500
            End
            Begin VB.TextBox TxtDataMovimento 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   5450
               MaxLength       =   10
               TabIndex        =   9
               Top             =   200
               Width           =   1000
            End
            Begin VB.TextBox TxtUsuarioCadastro 
               BackColor       =   &H8000000F&
               ForeColor       =   &H00000080&
               Height          =   315
               Left            =   1830
               Locked          =   -1  'True
               MaxLength       =   30
               TabIndex        =   71
               Top             =   3430
               Width           =   3600
            End
            Begin VB.TextBox TxtDataPedido 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   3400
               MaxLength       =   10
               TabIndex        =   7
               Top             =   200
               Width           =   1000
            End
            Begin VB.TextBox TxtPrazo 
               Height          =   285
               Left            =   1170
               MaxLength       =   30
               TabIndex        =   20
               Top             =   800
               Width           =   2100
            End
            Begin VB.TextBox TxtTransportador 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1170
               MaxLength       =   11
               TabIndex        =   28
               Top             =   1100
               Width           =   1300
            End
            Begin VB.TextBox TxtDestinatario 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1170
               MaxLength       =   7
               TabIndex        =   14
               Top             =   500
               Width           =   1000
            End
            Begin VB.TextBox TxtEmpresa 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   7080
               Locked          =   -1  'True
               MaxLength       =   2
               TabIndex        =   11
               Top             =   200
               Width           =   420
            End
            Begin VB.TextBox TxtRegistro 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   1170
               MaxLength       =   16
               TabIndex        =   5
               Top             =   200
               Width           =   1500
            End
            Begin VB.Label Label30 
               AutoSize        =   -1  'True
               Caption         =   "&Base DV/ST:"
               Height          =   210
               Left            =   2650
               TabIndex        =   55
               Top             =   2580
               Width           =   930
            End
            Begin VB.Label Label29 
               AutoSize        =   -1  'True
               Caption         =   "&Vr. ICMS-DV/ST:"
               Height          =   210
               Left            =   5100
               TabIndex        =   57
               Top             =   2580
               Width           =   1200
            End
            Begin VB.Label LblVrIss 
               AutoSize        =   -1  'True
               Caption         =   "&Vr.Iss :"
               Height          =   210
               Left            =   7850
               TabIndex        =   78
               Top             =   3240
               Width           =   525
            End
            Begin VB.Label LvlVrServicos 
               AutoSize        =   -1  'True
               Caption         =   "&Vr.Servicos :"
               Height          =   210
               Left            =   7850
               TabIndex        =   279
               Top             =   2970
               Width           =   960
            End
            Begin VB.Label LblStatusDescricao 
               Alignment       =   2  'Center
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   9330
               TabIndex        =   18
               Tag             =   "0"
               Top             =   500
               Width           =   1050
            End
            Begin VB.Label Label24 
               AutoSize        =   -1  'True
               Caption         =   "&Global :"
               Height          =   210
               Left            =   7850
               TabIndex        =   75
               Top             =   2610
               Width           =   540
            End
            Begin VB.Label Label23 
               AutoSize        =   -1  'True
               Caption         =   "&Doc.Vinculado :"
               Height          =   210
               Left            =   3645
               TabIndex        =   21
               Top             =   810
               Width           =   1140
            End
            Begin VB.Label Label20 
               AutoSize        =   -1  'True
               Caption         =   "&Vr. ICMS-ST:"
               Height          =   210
               Left            =   5100
               TabIndex        =   53
               Top             =   2295
               Width           =   930
            End
            Begin VB.Label LblComissao 
               AutoSize        =   -1  'True
               Caption         =   "&Comissão :"
               Height          =   210
               Left            =   6255
               TabIndex        =   23
               Top             =   795
               Width           =   795
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "&Status:"
               Height          =   210
               Index           =   6
               Left            =   8400
               TabIndex        =   16
               Top             =   500
               Width           =   510
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               Caption         =   "&Desp.Acess:"
               Height          =   210
               Left            =   75
               TabIndex        =   39
               Top             =   1995
               Width           =   945
            End
            Begin VB.Label Label14 
               Caption         =   "Calcular Automaticamente :"
               Height          =   420
               Left            =   75
               TabIndex        =   295
               Top             =   3310
               Width           =   885
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               Caption         =   "&Outros Desc:"
               Height          =   210
               Left            =   7850
               TabIndex        =   59
               Top             =   1695
               Width           =   960
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "&Base ST :"
               Height          =   210
               Left            =   2650
               TabIndex        =   51
               Top             =   2295
               Width           =   705
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               Caption         =   "&Num.N.Fiscal/Série :"
               Height          =   210
               Left            =   5520
               TabIndex        =   72
               Top             =   3200
               Width           =   1440
            End
            Begin VB.Label LblFrete 
               AutoSize        =   -1  'True
               Caption         =   "Frete:1-Emit/2-Destin:"
               Height          =   210
               Left            =   8400
               TabIndex        =   35
               Top             =   1395
               Width           =   1545
            End
            Begin VB.Label Label18 
               AutoSize        =   -1  'True
               Caption         =   "&Associado"
               Height          =   210
               Left            =   75
               TabIndex        =   32
               Top             =   1395
               Width           =   780
            End
            Begin VB.Label LblAssociadoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   2200
               TabIndex        =   34
               Top             =   1400
               Width           =   5895
            End
            Begin VB.Label LblPlaca 
               AutoSize        =   -1  'True
               Caption         =   "&Placa : "
               Height          =   210
               Left            =   8400
               TabIndex        =   30
               Top             =   1095
               Width           =   525
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "&CFOP :"
               Height          =   210
               Index           =   2
               Left            =   6390
               TabIndex        =   68
               Top             =   2900
               Width           =   495
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "&Entrada/Saida :"
               Height          =   210
               Index           =   1
               Left            =   8400
               TabIndex        =   25
               Top             =   795
               Width           =   1095
            End
            Begin VB.Label LblTipoMovimento 
               AutoSize        =   -1  'True
               Caption         =   "&Tipo Movto :"
               Height          =   210
               Left            =   75
               TabIndex        =   65
               Top             =   2900
               Width           =   870
            End
            Begin VB.Label LblTipoMovimentoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   1755
               TabIndex        =   67
               Top             =   2900
               Width           =   4545
            End
            Begin VB.Label LblIpi 
               AutoSize        =   -1  'True
               Caption         =   "&Vr.  IPI :"
               Height          =   210
               Left            =   5100
               TabIndex        =   49
               Top             =   1995
               Width           =   555
            End
            Begin VB.Label LblIcms 
               AutoSize        =   -1  'True
               Caption         =   "&Vr. ICMS:"
               Height          =   210
               Left            =   5100
               TabIndex        =   45
               Top             =   1695
               Width           =   675
            End
            Begin VB.Label LblSegFrete 
               AutoSize        =   -1  'True
               Caption         =   "&Seg/Frete :"
               Height          =   210
               Left            =   75
               TabIndex        =   37
               Top             =   1695
               Width           =   795
            End
            Begin VB.Label LblDesconto 
               AutoSize        =   -1  'True
               Caption         =   "&Desc.Mercad:"
               Height          =   210
               Left            =   75
               TabIndex        =   41
               Top             =   2295
               Width           =   1005
            End
            Begin VB.Label LblBaseIpi 
               AutoSize        =   -1  'True
               Caption         =   "&Base IPI :"
               Height          =   210
               Left            =   2650
               TabIndex        =   47
               Top             =   1995
               Width           =   660
            End
            Begin VB.Label LblBaseIcms 
               AutoSize        =   -1  'True
               Caption         =   "&Base ICMS:"
               Height          =   210
               Left            =   2650
               TabIndex        =   43
               Top             =   1695
               Width           =   825
            End
            Begin VB.Label LblValorContabil 
               AutoSize        =   -1  'True
               Caption         =   "&Vr.Contábil :"
               Height          =   210
               Left            =   7850
               TabIndex        =   61
               Top             =   1995
               Width           =   885
            End
            Begin VB.Label LblValorTotal 
               AutoSize        =   -1  'True
               Caption         =   "&Vr.Total :"
               Height          =   210
               Left            =   7850
               TabIndex        =   63
               Top             =   2295
               Width           =   660
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "&Movto/Saída :"
               Height          =   210
               Index           =   0
               Left            =   4455
               TabIndex        =   8
               Top             =   195
               Width           =   975
            End
            Begin VB.Label LblUsuarioCadastro 
               AutoSize        =   -1  'True
               Caption         =   "Usuário :"
               Height          =   210
               Left            =   1830
               TabIndex        =   70
               Top             =   3200
               Width           =   645
            End
            Begin VB.Label LblData 
               AutoSize        =   -1  'True
               Caption         =   "&Emissão:"
               Height          =   210
               Left            =   2700
               TabIndex        =   6
               Top             =   195
               Width           =   645
            End
            Begin VB.Label LblPrazo 
               AutoSize        =   -1  'True
               Caption         =   "&Prazo Pgto :"
               Height          =   210
               Left            =   75
               TabIndex        =   19
               Top             =   795
               Width           =   870
            End
            Begin VB.Label LblTransportadorDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   2500
               TabIndex        =   29
               Top             =   1100
               Width           =   5595
            End
            Begin VB.Label LblTransp 
               AutoSize        =   -1  'True
               Caption         =   "&Transportador:"
               Height          =   210
               Left            =   75
               TabIndex        =   27
               Top             =   1095
               Width           =   1080
            End
            Begin VB.Label LblDestinatarioDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               ForeColor       =   &H000000C0&
               Height          =   285
               Left            =   2220
               TabIndex        =   15
               Top             =   500
               Width           =   5865
            End
            Begin VB.Label LblDest 
               AutoSize        =   -1  'True
               Caption         =   "&Destinatário:"
               Height          =   210
               Left            =   75
               TabIndex        =   13
               Top             =   500
               Width           =   900
            End
            Begin VB.Label LblEmpresaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   7510
               TabIndex        =   12
               Top             =   200
               Width           =   2850
            End
            Begin VB.Label LblEmpresa 
               AutoSize        =   -1  'True
               Caption         =   "&Empr.:"
               Height          =   210
               Left            =   6600
               TabIndex        =   10
               Top             =   195
               Width           =   450
            End
            Begin VB.Label LblRegistro 
               AutoSize        =   -1  'True
               Caption         =   "&Registro :"
               Height          =   210
               Left            =   75
               TabIndex        =   4
               Top             =   195
               Width           =   690
            End
         End
         Begin Threed.SSFrame SSFrame5 
            Height          =   3800
            Left            =   -74880
            TabIndex        =   287
            Top             =   800
            Width           =   10500
            _Version        =   65536
            _ExtentX        =   18521
            _ExtentY        =   6703
            _StockProps     =   14
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSFrame FraObsFiscalTab 
            DragMode        =   1  'Automatic
            Height          =   3795
            Left            =   -74850
            TabIndex        =   274
            Tag             =   "TabSize"
            Top             =   750
            Width           =   10500
            _Version        =   65536
            _ExtentX        =   18521
            _ExtentY        =   6703
            _StockProps     =   14
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Begin VB.TextBox TxtObservacaoDecreto 
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1500
               Left            =   3150
               MaxLength       =   4000
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   278
               Tag             =   "3"
               ToolTipText     =   "[Shift] + [Enter] para Pular de Linha"
               Top             =   1950
               Width           =   6630
            End
            Begin VB.TextBox TxtObservacaoFiscal 
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1500
               Left            =   3150
               MaxLength       =   4000
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   276
               Tag             =   "3"
               ToolTipText     =   "[Shift] + [Enter] para Pular de Linha"
               Top             =   250
               Width           =   6630
            End
            Begin VB.Label Label32 
               AutoSize        =   -1  'True
               Caption         =   "&Observações Fiscal :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Left            =   240
               TabIndex        =   275
               Top             =   250
               Width           =   1830
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "&Observações Decretos :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   8
               Left            =   240
               TabIndex        =   277
               Top             =   1950
               Width           =   2085
            End
         End
         Begin VB.Label LblBloqueio 
            Alignment       =   2  'Center
            BackColor       =   &H000000FF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "TODOS OS ACESSOS E ALTERAÇÕES DESTE REGISTRO ESTÃO BLOQUEADOS-NÃO ACEITARÁ MANUTENÇÃO"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   285
            Left            =   150
            TabIndex        =   2
            Tag             =   "TabSize"
            Top             =   510
            Visible         =   0   'False
            Width           =   10500
         End
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   180
         TabIndex        =   294
         Top             =   5300
         Width           =   10455
         _Version        =   65536
         _ExtentX        =   18441
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   300
         TabIndex        =   288
         Top             =   5400
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaPedido.frx":F1FD
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   660
         TabIndex        =   280
         Top             =   5400
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaPedido.frx":F94F
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   1020
         TabIndex        =   281
         Top             =   5400
         Width           =   2955
         _ExtentX        =   5212
         _ExtentY        =   688
         _Version        =   393216
         TickStyle       =   3
      End
      Begin Threed.SSCommand Proximo 
         Height          =   360
         Left            =   4080
         TabIndex        =   282
         Top             =   5400
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaPedido.frx":100A1
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4440
         TabIndex        =   283
         Top             =   5400
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaPedido.frx":107F3
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4800
         TabIndex        =   284
         Top             =   5400
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmVendaPedido.frx":10F45
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   178
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   6510
         TabIndex        =   285
         Top             =   5460
         Width           =   1200
      End
      Begin VB.OptionButton OptDestinatario 
         Caption         =   "Fornecedor"
         Height          =   195
         Left            =   7830
         TabIndex        =   286
         Top             =   5460
         Width           =   1200
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   60
         Top             =   5610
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
      Begin Threed.SSCommand CmdConferidoGeral 
         Height          =   360
         Left            =   5490
         TabIndex        =   291
         ToolTipText     =   "Calcular e Conferir Automaticamente"
         Top             =   5400
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   19.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "FrmVendaPedido.frx":114DF
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10710
         TabIndex        =   293
         ToolTipText     =   "EFETIVAR"
         Top             =   5220
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmVendaPedido.frx":117F9
      End
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   10830
         Top             =   5490
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   13
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaPedido.frx":120D3
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaPedido.frx":123EF
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaPedido.frx":1270B
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaPedido.frx":12A27
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaPedido.frx":13303
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaPedido.frx":1361F
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaPedido.frx":13A73
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaPedido.frx":13EC7
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaPedido.frx":141E3
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaPedido.frx":144FD
               Key             =   ""
            EndProperty
            BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaPedido.frx":14817
               Key             =   ""
            EndProperty
            BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaPedido.frx":14B31
               Key             =   ""
            EndProperty
            BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaPedido.frx":14E4B
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label LblNavegacao 
         Alignment       =   2  'Center
         BackColor       =   &H80000002&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000009&
         Height          =   195
         Left            =   270
         TabIndex        =   292
         Top             =   4890
         Width           =   10890
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   289
      Top             =   0
      Width           =   11460
      _ExtentX        =   20214
      _ExtentY        =   635
      ButtonWidth     =   609
      ButtonHeight    =   582
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImlOpcoes"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   15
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
            Key             =   "CmdDuplicar"
            Object.ToolTipText     =   "Duplicar Pedidos"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdReemitir"
            Object.ToolTipText     =   "Re-Emissão da Nota Fiscal/Boletos"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdEfetivar"
            Object.ToolTipText     =   "Efetivar e Desefetivar"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdReSize"
            Object.ToolTipText     =   "Formulário com Tecnologia Linner ReSizer"
            ImageIndex      =   13
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmVendaPedido"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Function GetComputerName Lib "kernel32" Alias "GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long
Dim Biometria As String
Dim AjustarSubItem As Boolean
Dim Aliquota As Double
Dim AliquotaPadrao As Double
Dim BotaoGravar As Boolean
Dim CfopME(30) As String
Dim Condicao1 As String
Dim Condicao2 As String
Dim CpoMeQtd As Integer
Dim DataPedido As String
Dim Dba As Boolean
Dim DecretoCodigo  As String
Dim DecretoProduto  As String
Dim DescontoAjustado As Boolean
Dim EmpresaBasica As String
Dim EmpresaCabeca As String
Dim EmpresaUnificada As Boolean
Dim EppNacional As Boolean
Dim FisJur As Boolean
Dim Fisco As Boolean
Dim ForaEstado As Boolean
Dim FormatarPres As String
Dim GeradoDireto As Boolean
Dim IpiBaseDev As Double
Dim IpiDevolucao As Boolean
Dim LocalCobr As String
Dim MicroEmpresa As Boolean
Dim Ms As String
Dim Ms_EstoqueOnLine  As String
Dim Ms_EstoqueOnLineOk As Boolean
Dim Observacao As String
Dim Opcao As String
Dim OpcaoBase As String
Dim OrgaoPublico As Boolean
Dim OrigemBusca As String
Dim Registro As String
Dim ShifthPres As Boolean
Dim TblVendaPedido As Recordset
Dim TblVendaPedidoAux As Recordset
Dim TipoContabil As Boolean
Dim TipoDestinatario As String
Dim TipoSTrib As String
Dim VlTotalBaseIcms As Double
Dim VlTotalIcms As Double
Dim TxtBloqueioFinal As String
Dim UnidadeProduto As String
Dim UnitarioOld As Double
Dim VerificacaoContabil As Boolean
'*********************************************************************************************************************************
Dim CepEntr As String
Dim EnderecoEntr As String
Dim BairroEntr As String
Dim NumeroEntr As String
'*********************************************************************************************************************************
Private ToolTip As cTooltip
'*********************************************************************************************************************************
'**************************************************** GRID ***********************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridVendaPedidoItem As Recordset
Attribute TblGridVendaPedidoItem.VB_VarHelpID = -1
Dim WithEvents TblGridVendaParcela As Recordset
Attribute TblGridVendaParcela.VB_VarHelpID = -1
Dim WithEvents TblGridVendaPedidoFiscais As Recordset
Attribute TblGridVendaPedidoFiscais.VB_VarHelpID = -1
Dim WithEvents TblGridVendaPedidoComissao As Recordset
Attribute TblGridVendaPedidoComissao.VB_VarHelpID = -1
'*********************************************************************************************************************************
'************************************************** SERVICO **********************************************************************
'*********************************************************************************************************************************
Dim ColunaVrServicosel As String
Dim WithEvents TblGridVendaPedidoServ As Recordset
Attribute TblGridVendaPedidoServ.VB_VarHelpID = -1
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub Form_Load()
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************

'PEDIDOSREGISTRO

'FK_ESTGEMS_VENDAPEDIDO
'FK_ORCAMEN_FAT
'FK_VENDAPEDIDOCOMISSAO_1010
'FK_VENDAPEDIDOCOMISSAO_REG
'FK_VENDAPEDIDOFISCAIS_REGISTRO
'FK_VENDAPEDIDOITEM_1010
'FK_VENDAPEDIDOITEM_REGISTRO
'FK_VENDAPEDIDOPARCELA_1010
'FK_VENDAPEDIDOPARCELA_REGISTRO
'FK_VENDAPEDIDOSERV_1010
'FK_VENDAPEDIDOSERV_REGISTRO
'FK_VENDAPEDIDOSPEDOBS_RG
'FK_VENDAPEDIDOSUBITEM_REGISTRO

'ALTER TABLE ESTGEMS                   MODIFY (VENDAPEDIDO     VARCHAR2(16));
'ALTER TABLE VENDAPEDIDOCOMISSAO       MODIFY (REGISTRO        VARCHAR2(16));
'ALTER TABLE VENDAPEDIDOEXPORT         MODIFY (REGISTRO        VARCHAR2(16));
'ALTER TABLE VENDAPEDIDOFISCAIS        MODIFY (REGISTRO        VARCHAR2(16));
'ALTER TABLE VENDAPEDIDOITEM           MODIFY (REGISTRO        VARCHAR2(16));
'ALTER TABLE VENDAPEDIDOPARCELA        MODIFY (REGISTRO        VARCHAR2(16));
'ALTER TABLE VENDAPEDIDOSERV           MODIFY (REGISTRO        VARCHAR2(16));
'ALTER TABLE VENDAPEDIDOSPEDOBS        MODIFY (REGISTRO        VARCHAR2(16));
'ALTER TABLE VENDAPEDIDO               MODIFY (REGISTRO        VARCHAR2(16));


''ALTER TABLE ESTGEMS                 DISABLE   CONSTRAINT FK_ESTGEMS_VENDAPEDIDO;
''ALTER TABLE VENDAPEDIDOCOMISSAO     DISABLE   CONSTRAINT FK_VENDAPEDIDOCOMISSAO_REGISTRO;
''ALTER TABLE VENDAPEDIDOEXPORT       DISABLE   CONSTRAINT FK_VENDAPEDIDOEXPORT_REGISTRO;
''ALTER TABLE VENDAPEDIDOFISCAIS      DISABLE   CONSTRAINT FK_VENDAPEDIDOFISCAIS_REGISTRO;
''ALTER TABLE VENDAPEDIDOITEM         DISABLE   CONSTRAINT FK_VENDAPEDIDOITEM_REGISTRO;
''ALTER TABLE VENDAPEDIDOPARCELA      DISABLE   CONSTRAINT FK_VENDAPEDIDOPARCELA_REGISTRO;
''ALTER TABLE VENDAPEDIDOSERV         DISABLE   CONSTRAINT FK_VENDAPEDIDOSERV_REGISTRO;
''ALTER TABLE VENDAPEDIDOSPEDOBS      DISABLE   CONSTRAINT FK_VENDAPEDIDOSPEDOBS_RG;
''
''
''TRUNCATE TABLE VENDAPEDIDOCOMISSAO_1010;
''TRUNCATE TABLE VENDAPEDIDOITEM_1010;
''TRUNCATE TABLE VENDAPEDIDOPARCELA_1010;
''TRUNCATE TABLE VENDAPEDIDOSERV_1010;
''
''DROP  TABLE VENDAPEDIDOCOMISSAO_1010;
''DROP  TABLE VENDAPEDIDOITEM_1010;
''DROP  TABLE VENDAPEDIDOPARCELA_1010;
''DROP  TABLE VENDAPEDIDOSERV_1010;
''
''
''
''ALTER TABLE VENDAPEDIDOCOMISSAO     DROP   CONSTRAINT FK_VENDAPEDIDOCOMISSAO_1010;
''ALTER TABLE VENDAPEDIDOITEM         DROP   CONSTRAINT FK_VENDAPEDIDOITEM_1010;
''ALTER TABLE VENDAPEDIDOPARCELA      DROP   CONSTRAINT FK_VENDAPEDIDOPARCELA_1010;
''ALTER TABLE VENDAPEDIDOSERV         DROP   CONSTRAINT FK_VENDAPEDIDOSERV_1010;
''
''
''UPDATE ESTGEMS                   SET VENDAPEDIDO = SUBSTR(VENDAPEDIDO,1,2)||'00000000'||SUBSTR(VENDAPEDIDO,3) WHERE LENGTH(VENDAPEDIDO) = 8 ;
''UPDATE VENDAPEDIDOCOMISSAO       SET REGISTRO    = SUBSTR(REGISTRO,1,2)||'00000000'||SUBSTR(REGISTRO,3)       WHERE LENGTH(REGISTRO) = 8 ;
''UPDATE VENDAPEDIDOEXPORT         SET REGISTRO    = SUBSTR(REGISTRO,1,2)||'00000000'||SUBSTR(REGISTRO,3)       WHERE LENGTH(REGISTRO) = 8 ;
''UPDATE VENDAPEDIDOFISCAIS        SET REGISTRO    = SUBSTR(REGISTRO,1,2)||'00000000'||SUBSTR(REGISTRO,3)       WHERE LENGTH(REGISTRO) = 8 ;
''UPDATE VENDAPEDIDOITEM           SET REGISTRO    = SUBSTR(REGISTRO,1,2)||'00000000'||SUBSTR(REGISTRO,3)       WHERE LENGTH(REGISTRO) = 8 ;
''UPDATE VENDAPEDIDOPARCELA        SET REGISTRO    = SUBSTR(REGISTRO,1,2)||'00000000'||SUBSTR(REGISTRO,3)       WHERE LENGTH(REGISTRO) = 8 ;
''UPDATE VENDAPEDIDOSERV           SET REGISTRO    = SUBSTR(REGISTRO,1,2)||'00000000'||SUBSTR(REGISTRO,3)       WHERE LENGTH(REGISTRO) = 8 ;
''UPDATE VENDAPEDIDOSPEDOBS        SET REGISTRO    = SUBSTR(REGISTRO,1,2)||'00000000'||SUBSTR(REGISTRO,3)       WHERE LENGTH(REGISTRO) = 8 ;
''UPDATE VENDAPEDIDO               SET REGISTRO    = SUBSTR(REGISTRO,1,2)||'00000000'||SUBSTR(REGISTRO,3)       WHERE LENGTH(REGISTRO) = 8 ;
''COMMIT;
''
''
''ALTER TABLE ESTGEMS                 ENABLE   CONSTRAINT FK_ESTGEMS_VENDAPEDIDO;
''ALTER TABLE VENDAPEDIDOCOMISSAO     ENABLE   CONSTRAINT FK_VENDAPEDIDOCOMISSAO_REGISTRO;
''ALTER TABLE VENDAPEDIDOEXPORT       ENABLE   CONSTRAINT FK_VENDAPEDIDOEXPORT_REGISTRO;
''ALTER TABLE VENDAPEDIDOFISCAIS      ENABLE   CONSTRAINT FK_VENDAPEDIDOFISCAIS_REGISTRO;
''ALTER TABLE VENDAPEDIDOITEM         ENABLE   CONSTRAINT FK_VENDAPEDIDOITEM_REGISTRO;
''ALTER TABLE VENDAPEDIDOPARCELA      ENABLE   CONSTRAINT FK_VENDAPEDIDOPARCELA_REGISTRO;
''ALTER TABLE VENDAPEDIDOSERV         ENABLE   CONSTRAINT FK_VENDAPEDIDOSERV_REGISTRO;
''ALTER TABLE VENDAPEDIDOSPEDOBS      ENABLE   CONSTRAINT FK_VENDAPEDIDOSPEDOBS_RG;
    
  



'*********************************************************************************************************************************
    ServerOk = "OK"
    '****************************************************************************************************************************
    GeraNomeTabelaDestinatario
    '****************************************************************************************************************************
    SQL = "SELECT Nome FROM MnuUsuario WHERE Usuario = " + MSqlStr(UsuarioOracle)
    Set TblUsu = AbreTabela.SqlSELECT(SQL)
    Nome = TblUsu("Nome")
    Set TblUsu = Nothing
    Fisco = False: Dba = False
    If InStr(Nome, "(DBA)") <> 0 Then Fisco = True: Dba = True
    If InStr(Nome, "(ADM)") <> 0 Then Fisco = True
    If InStr(Nome, "(FISCO)") <> 0 Then Fisco = True
    CmdConferidoGeral.Visible = False
    '****************************************************************************************************************************
    If FlagVendaPedidoFicha = True And TblWorkEmp("Empresa") <= "50" Then
        EmpresaBasica = MFormat(TblWorkEmp("Empresa") + 50, "##")
    Else
        EmpresaBasica = TblWorkEmp("Empresa")
    End If
    '****************************************************************************************************************************
    VerificacaoContabil = False
    If Transfer = "CONTABIL" Or Transfer = "PAGARAUTOK" Or MLeft(Transfer, ":") = "CONSULTA" Then
        VerificacaoContabil = True
    End If
    '****************************************************************************************************************************
    EmpresaCabeca = Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Faturamento")
    '****************************************************************************************************************************
    ProdutoFormacao
    '****************************************************************************************************************************
    '********************************************* EPP E MICROEMPRESA ***********************************************************
    '****************************************************************************************************************************
    SQL = "SELECT Tipo,AliquotaPadrao FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)

    If TblCons.EOF Then
       MsgBox "Aliquota Padrão de Icms Não Cadastrada para esta empresa", vbExclamation, "Atenção ! ! !"
       AliquotaPadrao = 0
       EppNacional = False
    Else
       AliquotaPadrao = TblCons("AliquotaPadrao")
    End If

    If AliquotaPadrao = 0 Then
       ChkAliquotaPadrao.Value = 0
    Else
       ChkAliquotaPadrao.Value = 1
    End If
    If Not (TblCons.EOF) Then
        If TblCons("Tipo") = "M" And TblCons("AliquotaPadrao") = 0 Then
            EppNacional = True
        Else
            EppNacional = False
        End If
        If TblCons("Tipo") = "M" And TblCons("AliquotaPadrao") <> 0 Then
            EppNacional = True
        End If
        If TblCons("Tipo") = "I" And TblCons("AliquotaPadrao") <> 0 Then
            SimplesNacional = True
        Else
            SinplesNacional = False
        End If
        
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
   'On Error Resume Next
    '****************************************************************************************************************************
    '********************************************* VENDAPEDIDOITEM **************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "VendaPedidoItemTmp"
    IndiceTmp = "Produto"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    Set TblGridVendaPedidoItem = New Recordset
    '****************************************************************************************************************************
    '********************************************* VENDAPEDIDOPARCELA ***********************************************************
    '****************************************************************************************************************************
    TabelaTmp = "VendaPedidoParcelaTmp"
    IndiceTmp = "Ordem"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    Set TblGridVendaParcela = New Recordset
    '****************************************************************************************************************************
    '********************************************* VENDAPEDIDOFISCAIS ***********************************************************
    '****************************************************************************************************************************
    TabelaTmp = "VendaPedidoFiscaisTmp"
    IndiceTmp = "TipoMovimento,Cfop,Aliquota,Decreto"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    Set TblGridVendaPedidoFiscais = New Recordset
    '****************************************************************************************************************************
    '********************************************* VENDAPEDIDOCOMISSAO **********************************************************
    '****************************************************************************************************************************
    TabelaTmp = "VendaPedidoComissaoTmp"
    IndiceTmp = "Produto"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    Set TblGridVendaPedidoComissao = New Recordset
    '****************************************************************************************************************************
    '********************************************* SERVICO **********************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "VendaPedidoServTmp"
    IndiceTmp = "Produto, Registro"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    Set TblGridVendaPedidoServ = New Recordset
    '****************************************************************************************************************************
    ReSizePosition Me
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    PosicionarGrid
    Ativa_Botao
    '****************************************************************************************************************************
    'CFOP Não Validos Para Micro Empresa
    '****************************************************************************************************************************
    CfopME(1) = "???-.........................."
    CfopME(2) = "103-Venda Prod.Estb.Efet.Fora Estb"
    CfopME(3) = "107-Venda.Prod.N.Contr"
    CfopME(4) = "108-Revenda.Prod.N.Contr"
    CfopME(5) = "124-Industrialização"
    CfopME(6) = "300-P.S.Comunicacao"
    CfopME(7) = "554-Remessa Ativo Imob"
    CfopME(8) = "557-Transf.Uso Consumo"
    CfopME(9) = "151-Transf.Estabelecimento"
    CfopME(10) = "152-Transf.Terceiros"
    CfopME(11) = "405-Venda.S.Trib."
    CfopME(12) = "552-Transf.Ativo Imob"
    CfopME(13) = "556-Dev.Mat.Consumo"
    CfopME(14) = "901-Remessa Industrializacao"
    CfopME(15) = "902-Retorno Industrializacao"
    CfopME(16) = "903-Devol.Industrializacao"
    CfopME(17) = "905-Remessa.Dep.Fechado"
    CfopME(18) = "909-Ret.Comodato"
    CfopME(19) = "911-Remessa Demonstração"
    CfopME(20) = "912-Remessa Demonstração"
    CfopME(21) = "913-Demonstração"
    CfopME(22) = "915-Remessa Conserto"
    CfopME(23) = "916-Retorno Conserto"
    CfopME(24) = "921-Dev.Vasilhame"
    CfopME(25) = "922-Simples Fatura"
    CfopME(26) = "949-Prest.Servico"
    CpoMeQtd = 26
    '****************************************************************************************************************************
    '********************************************* TOOLTIPMULTIPLAS LINHAS ******************************************************
    '****************************************************************************************************************************
    Dim ToolTipFont As New StdFont
    ToolTipFont.Name = "Courier New"
    ToolTipFont.Size = 8
    Set ToolTip = New cTooltip
    Dim Ms As String
    With ToolTip
        .Create Me.hwnd
        .MaxWidth = 400                                                                            'IN PIXELS
        .VisibleTime = 10000                                                                       'IN MILLISECONDS,2000 = 2 SECONDS
        .DelayTime = 500                                                                           'IN MILLISECONDS
        '************************************************************************************************************************
        '***************************************** TxtIcms **********************************************************************
        '************************************************************************************************************************
        Ms = "Para Notas Fiscais de Complemento de ICMS :" + vbCrLf + vbCrLf
        Ms = Ms + "    1-Zerar o  Vr.Contabil e Vr.Total" + vbCrLf
        Ms = Ms + "    2-Na  Aba Fiscais Marque Calcular Fiscais Automaticamente" + vbCrLf
        Ms = Ms + "    3-Digitar na Observação-Complemento de Icms Ref. NF ..." + vbCrLf + vbCrLf
        Ms = Ms + "NA MESMA NOTA PODE-SE DIGITAR Complemento de Icms e IPI."
        .AddControl TxtIcms, Ms
        '************************************************************************************************************************
        '***************************************** TxtIpi ***********************************************************************
        '************************************************************************************************************************
        Ms = "Para Notas Fiscais de Complemento de IPI  :" + vbCrLf + vbCrLf
        Ms = Ms + "    1-Igualar o Vr.Contabil e Vr.Total ao Vr.IPI" + vbCrLf
        Ms = Ms + "    2-Na  Aba Fiscais Marque Calcular Fiscais Automaticamente" + vbCrLf
        Ms = Ms + "    3-Digitar na Observação-Complemento de Ipi Ref. NF ..." + vbCrLf + vbCrLf
        Ms = Ms + "NA MESMA NOTA PODE-SE DIGITAR Complemento de Icms e IPI."
        .AddControl TxtIpi, Ms
        '************************************************************************************************************************
        '***************************************** TxtOutrosDescontos ***********************************************************
        '************************************************************************************************************************
        Ms = "NOTAS FISCAIS NORMAIS :" + vbCrLf
        Ms = Ms + "    O  Valor  Informado neste campo  Abaterá" + vbCrLf
        Ms = Ms + "    proporcionalmente  a  Base de Calculo de" + vbCrLf
        Ms = Ms + "    Icms , Valor Contabil e demais calculos." + vbCrLf + vbCrLf
        Ms = Ms + "NOTAS FISCAIS DE ORGÃO PUBLICO ESTADUAL :" + vbCrLf
        Ms = Ms + "    O  Sistema carregará neste campo o Valor" + vbCrLf
        Ms = Ms + "    do Icms abatendo no valor contabil." + vbCrLf
        .AddControl TxtOutrosDescontos, Ms
        '************************************************************************************************************************
        .AddControl TxtDestinatario, ""
    End With
    '****************************************************************************************************************************
    'AjustarFiscais
    '****************************************************************************************************************************
    GeradoDireto = False
    '****************************************************************************************************************************
    If UCase(Transfer) = UCase("FrmVendaOrc") Or UCase(Transfer) = UCase("FrmVendaPedidoRxVar") Then
        '************************************************************************************************************************
        AjustarCalculos
        '************************************************************************************************************************
        Unload Me
        Exit Sub
    End If
    '****************************************************************************************************************************
    If UCase(Transfer) = UCase("FrmVendaOrc") Then
        '************************************************************************************************************************
        AjustarCalculos
        '************************************************************************************************************************
        Unload Me
        Exit Sub
    End If
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    'AjustarParcelas
    '****************************************************************************************************************************
    OrigemBusca = ""
    If UCase(Mid(Transfer, 9)) = UCase("FrmVendaPedidoDuplicata") Then
        Me.Show
        OrigemBusca = "FrmVendaPedidoDuplicata"
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRegistro = Left(Transfer, 8)
        Opcao = "A"
        '************************************************************************************************************************
        CriarTabelaTmp
        '************************************************************************************************************************
        LblNavegacaoDescricao
        SQL = "SELECT Registro ,UsuarioCadastro, CanceladoOk FROM VendaPedido WHERE Registro = " + MSqlStr(TxtRegistro)
        Set TblVendaPedido = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Ler_Tabela
        TabNavegacao.Tab = 2
        On Error Resume Next
        CmdParcela(0).SetFocus
        On Error GoTo 0
    End If
        'AjustarNumeracaoNf
        '****************************************************************************************************************************
    VerificacaoContabil = False
    If Transfer = "CONTABIL" Or Transfer = "PAGARAUTOK" Or MLeft(Transfer, ":") = "CONSULTA" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&OK"
        Gravar.Enabled = False
        If MLeft(Transfer, ":") = "CONSULTA" Then
           TxtRegistro = MRight(Transfer, ":")
        End If
        TabNavegacao.Tab = 0: TxtRegistro.SetFocus
        TlbOpcoes.Visible = False
        VerificacaoContabil = True
    End If
    '****************************************************************************************************************************
    ReSizePosition Me
    '****************************************************************************************************************************
    Cnpj01 = ""
    Cnpj02 = ""
    '****************************************************************************************************************************
    SQL = "SELECT Cnpj  FROM CadEmpresa WHERE Codigo = '01'"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then Cnpj01 = Left(TblCons("Cnpj"), 10)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Cnpj  FROM CadEmpresa WHERE Codigo = '02'"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then Cnpj02 = Left(TblCons("Cnpj"), 10)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    EmpresaUnificada = True
    If Cnpj01 <> Cnpj02 And Cnpj02 <> "" Then
       EmpresaUnificada = False
    End If
    '****************************************************************************************************************************
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
   '****************************************************************************************************************************
    ReSizeFormMouseMove Me
   '****************************************************************************************************************************
End Sub
Private Sub FraPrincipal_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
   '****************************************************************************************************************************
    ReSizeFormMouseMove Me
   '****************************************************************************************************************************
End Sub
'*******************************************************************************************************************************
Private Sub Form_Resize()
    If ReSizeTest(Me) = False Then Exit Sub
    ReSizeControl Me
    ReSizeForm Me
End Sub
'*******************************************************************************************************************************
Private Sub Ativa_Botao()
    '****************************************************************************************************************************
    '********************************************* FISCAIS 5 ********************************************************************
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    If EmpresaBasica > "50" Then
        FraFiscaisPrincipal.Visible = False
    End If
    Limpa_Campos
    Opcao = ""
    MensStatusBar ""
    CmdAtualizar.Visible = False
    '****************************************************************************************************************************
    TlbOpcoes.Buttons(1).Visible = False
    TlbOpcoes.Buttons(2).Visible = False
    TlbOpcoes.Buttons(3).Visible = False
    TlbOpcoes.Buttons(4).Visible = False
    TlbOpcoes.Buttons(5).Visible = False
    TlbOpcoes.Buttons(6).Visible = False
    TlbOpcoes.Buttons(7).Visible = False
    TlbOpcoes.Buttons(9).Visible = False
    TlbOpcoes.Buttons(10).Visible = False
    TlbOpcoes.Buttons(11).Visible = False
    TlbOpcoes.Buttons(13).Visible = False
    '****************************************************************************************************************************
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(5).Enabled = True
    TlbOpcoes.Buttons(6).Enabled = True
    TlbOpcoes.Buttons(7).Enabled = True
    TlbOpcoes.Buttons(9).Enabled = True
    TlbOpcoes.Buttons(10).Enabled = True
    TlbOpcoes.Buttons(11).Enabled = True
    TlbOpcoes.Buttons(13).Enabled = True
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
    OptRegistro.Visible = False
    OptDestinatario.Visible = False
    CmdConferidoGeral.Visible = False
    Desativa_Campos
    '****************************************************************************************************************************
    '********************************************* GRID *************************************************************************
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    CmdOkEfetivar.Visible = False
    '****************************************************************************************************************************
    '********************************************* BOTOES ***********************************************************************
    '****************************************************************************************************************************
    Dim Botao(20)
    Dim BotaoMax
    Botao(1) = "Inclusão"
    Botao(2) = "Exclusão"
    Botao(3) = "Alteração"
    Botao(4) = "Verificar"
    Botao(5) = "Consultar"
    Botao(6) = "Grid de Consulta"
    Botao(7) = "Listagens"
    Botao(8) = "Duplicar"
    Botao(9) = "Reemitir"
    Botao(10) = "Efetivações"
    '****************************************************************************************************************************
    BotaoMax = "10"
    '****************************************************************************************************************************
    '********************************************* ADICIONAR BOTOES *************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT * FROM MnuBotao WHERE Programa= " + MSqlStr(UCase("VendaPedido"))
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Botao = " + MSqlStr(BotaoMax)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = "DELETE MnuBotao WHERE Programa= " + MSqlStr(UCase("VendaPedido"))
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS OS BOTÕES" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO VendaPedido ." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox UCase(Ms), vbCritical, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM MnuBotao WHERE Programa= " + MSqlStr(UCase("VendaPedido"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        For A = 1 To Val(BotaoMax)
            SQL = "INSERT INTO MnuBotao(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Botao , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + "VALUES( " + Chr(13)
            SQL = SQL + MSqlStr(UCase("VendaPedido")) + ", " + Chr(13)
            SQL = SQL + MSqlStr(PFormat(A, "##")) + ", " + Chr(13)
            SQL = SQL + MSqlStr(Botao(A)) + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " BotaoAcesso = " + MSqlStr(Left(String(Val(BotaoMax), "X") + Space(20), 20))
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Programa = " + MSqlStr(UCase("VendaPedido"))
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    SQL = "SELECT BotaoAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " Programa = " + MSqlStr(UCase("VendaPedido")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + MSqlStr(UsuarioOracle) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Mid(TblCons("BotaoAcesso"), 1, 1) = "X" Then TlbOpcoes.Buttons(1).Visible = True
    If Mid(TblCons("BotaoAcesso"), 2, 1) = "X" Then TlbOpcoes.Buttons(2).Visible = True
    If Mid(TblCons("BotaoAcesso"), 3, 1) = "X" Then TlbOpcoes.Buttons(3).Visible = True
    If Mid(TblCons("BotaoAcesso"), 4, 1) = "X" Then TlbOpcoes.Buttons(4).Visible = True
    If Mid(TblCons("BotaoAcesso"), 5, 1) = "X" Then TlbOpcoes.Buttons(5).Visible = True
    If Mid(TblCons("BotaoAcesso"), 6, 1) = "X" Then TlbOpcoes.Buttons(6).Visible = True
    If Mid(TblCons("BotaoAcesso"), 7, 1) = "X" Then TlbOpcoes.Buttons(7).Visible = True
    If Mid(TblCons("BotaoAcesso"), 8, 1) = "X" Then TlbOpcoes.Buttons(9).Visible = True
    If Mid(TblCons("BotaoAcesso"), 9, 1) = "X" Then TlbOpcoes.Buttons(10).Visible = True
    If Mid(TblCons("BotaoAcesso"), 10, 1) = "X" Then TlbOpcoes.Buttons(11).Visible = True
    TlbOpcoes.Buttons(13).Visible = True
    '****************************************************************************************************************************
    If InStr(UCase(CaminhoSistema), UCase("\Livro")) <> 0 Then
        For A = 1 To 11
            If A = 4 Then A = 5
            TlbOpcoes.Buttons(A).Visible = False
        Next A
    End If
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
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
    TlbOpcoes.Buttons(10).Enabled = False
    TlbOpcoes.Buttons(11).Enabled = False
    TlbOpcoes.Buttons(13).Enabled = False
    Ativa_Campos
    '****************************************************************************************************************************
    '********************************************* GRID *************************************************************************
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    CmdOkEfetivar.Visible = True
    '****************************************************************************************************************************
End Sub
Private Sub Ativa_Campos()
    '****************************************************************************************************************************
    '********************************************* PASTAS ***********************************************************************
    '****************************************************************************************************************************
    Dim Pasta(20)
    Dim PastaOk(20) As Boolean
    Dim PastaMax
    '****************************************************************************************************************************
    Pasta(1) = "Cadastro":            PastaOk(1) = True
    Pasta(2) = "Produtos":            PastaOk(2) = True
    Pasta(3) = "Parcela":             PastaOk(3) = True
    Pasta(4) = "Observacao":          PastaOk(4) = True
    Pasta(5) = "Fiscais":             PastaOk(5) = True
    Pasta(6) = "Comissões":           PastaOk(6) = True
    Pasta(7) = "Servicos":            PastaOk(7) = True
    Pasta(8) = "ObsFiscal":           PastaOk(8) = True
    '****************************************************************************************************************************
    PastaMax = "08"
    '****************************************************************************************************************************
    '********************************************* ADICIONAR PASTAS *************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT * FROM MnuPasta WHERE Programa= " + MSqlStr(UCase("VendaPedido"))
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Pasta = " + MSqlStr(PastaMax)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = "DELETE MnuPasta WHERE Programa= " + MSqlStr(UCase("VendaPedido"))
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS AS PASTAS" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO VendaPedido ." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox UCase(Ms), vbCritical, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM MnuPasta WHERE Programa= " + MSqlStr(UCase("VendaPedido"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        For A = 1 To Val(PastaMax)
            SQL = "INSERT INTO MnuPasta(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Pasta , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + "VALUES( " + Chr(13)
            SQL = SQL + MSqlStr(UCase("VendaPedido")) + ", " + Chr(13)
            SQL = SQL + MSqlStr(PFormat(A, "##")) + ", " + Chr(13)
            SQL = SQL + MSqlStr(Pasta(A)) + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " PastaAcesso = " + MSqlStr(Left(String(Val(PastaMax), "X") + Space(20), 20))
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Programa = " + MSqlStr(UCase("VendaPedido"))
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT PastaAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " Programa = " + MSqlStr(UCase("VendaPedido")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + MSqlStr(UsuarioOracle) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    For A = 1 To Val(PastaMax)
        If Mid(TblCons("PastaAcesso"), A, 1) <> "X" Then PastaOk(A) = False
    Next A
    '****************************************************************************************************************************
    TxtRegistro.Enabled = True
    If Opcao = "D" Then Exit Sub
    If Opcao = "M" Then
        TxtConferidoOk.Enabled = True
        TxtEmitidoOk.Enabled = True
        TxtBoletoOk.Enabled = True
        TxtFaturaOk.Enabled = True
        TxtGemsOK.Enabled = True
        TxtReceberOk.Enabled = True
        TxtDuplicataOk.Enabled = True
        TxtCanceladoOk.Enabled = True
        Exit Sub
    End If
    If Opcao = "R" Then
        TxtSerie.Enabled = True
        TxtNota.Enabled = True
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    If PastaOk(1) = True Then
        TxtDataPedido.Enabled = True
        TxtEmpresa.Enabled = True
        TxtDestinatario.Enabled = True
        TxtTransportador.Enabled = True
        TxtPlaca.Enabled = True
        TxtFrete.Enabled = True
        TxtContabilCalcular.Enabled = True
        TxtAssociado.Enabled = True
        TxtCondicao.Enabled = True
        TxtComissao.Enabled = True
        TxtDocVinculo.Enabled = True
        TxtPrazo.Enabled = True
        TxtUsuarioCadastro.Enabled = True
        TxtDataMovimento.Enabled = True
        TxtEntSai.Enabled = True
        TxtIpi.Enabled = True
        '************************************************************************************************************************
        If TipoOracle = "INDUSTRIA" Or ((TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And (Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949")) Then
            TxtIpi.Locked = True
        Else
            TxtIpi.Locked = False
        End If
        '************************************************************************************************************************
        TxtIcms.Enabled = True
        TxtOutrosDescontos.Enabled = True
        TxtSegFrete.Enabled = True
        TxtDesconto.Enabled = True
        TxtDespAces.Enabled = True
        TxtBaseIpi.Enabled = True
        TxtBaseIcms.Enabled = True
        TxtBaseIcmsSt.Enabled = True
        TxtIcmsSt.Enabled = True
        TxtBaseIcmsDevSt.Enabled = True
        TxtIcmsDevSt.Enabled = True
        TxtVrServicos.Enabled = True
        TxtVrIss.Enabled = True
        TxtValorContabil.Enabled = True
        TxtValorTotal.Enabled = True
        TxtValorGlobal.Enabled = True
        TxtTipoMovimento.Enabled = True
        TxtCfop.Enabled = True
    End If
    '****************************************************************************************************************************
    '********************************************* PRODUTO 2 ********************************************************************
    '****************************************************************************************************************************
    If PastaOk(2) = True Then
        TxtFreteItem.Enabled = True
        TxtDescontoItem.Enabled = True
        FraProduto.Enabled = True
        TxtPesoLiquido.Enabled = True
        TxtPesoBruto.Enabled = True
        TxtVolume.Enabled = True
        TxtNumero.Enabled = True
    End If
    '****************************************************************************************************************************
    '********************************************* PARCELA 3 ********************************************************************
    '****************************************************************************************************************************
    If PastaOk(3) = True Then
        FraParcela.Enabled = True
        TxtLocal.Enabled = True
        TxtDataBaseFatura.Enabled = True
        TxtFormaPgto.Enabled = True
        TxtParcelaCalcular.Enabled = True
    End If
    '****************************************************************************************************************************
    '********************************************* OBSERVACAO 4 *****************************************************************
    '****************************************************************************************************************************
    If PastaOk(4) = True Then
        TxtObservacao.Enabled = True
        TxtDescricaoComplementar.Enabled = True
        TxtDescricaoComplementarOk.Enabled = True
        TxtComplemento.Enabled = True
    End If
    '****************************************************************************************************************************
    '********************************************* FISCAIS 5 ********************************************************************
    '****************************************************************************************************************************
    If PastaOk(5) = True And EmpresaBasica <= "50" Then
        FraFiscais.Enabled = True
        TxtFiscaisCalcular.Enabled = True
    End If
    TxtRegFiscal.Enabled = True
    '****************************************************************************************************************************
    '********************************************* COMISSAO 6 *******************************************************************
    '****************************************************************************************************************************
    If PastaOk(6) = True Then
        FraComissao.Enabled = True
        TxtComissaoCalcular.Enabled = True
    End If
    '****************************************************************************************************************************
    '********************************************* SERVICOS 7 *******************************************************************
    '****************************************************************************************************************************
    If PastaOk(7) = True Then
        FraServicoPrincipal.Enabled = True
    End If
    '****************************************************************************************************************************
    '********************************************* OBS.FISCAL 8 *****************************************************************
    '****************************************************************************************************************************
    If PastaOk(8) = True Then
        FraObsFiscalTab.Enabled = True
    End If
End Sub
Private Sub Desativa_Campos()
    If VerificacaoContabil = False Then
        TxtRegistro.Enabled = False
    End If
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    TxtDataPedido.Enabled = False
    TxtEmpresa.Enabled = False
    TxtSerie.Enabled = False
    TxtNota.Enabled = False
    TxtContabilCalcular.Enabled = False
    TxtDestinatario.Enabled = False
    TxtTransportador.Enabled = False
    TxtPlaca.Enabled = False
    TxtFrete.Enabled = False
    TxtAssociado.Enabled = False
    TxtCondicao.Enabled = False
    TxtComissao.Enabled = False
    TxtDocVinculo.Enabled = False
    TxtPrazo.Enabled = False
    TxtUsuarioCadastro.Enabled = False
    TxtDataMovimento.Enabled = False
    TxtEntSai.Enabled = False
    TxtIpi.Enabled = False
    TxtIcms.Enabled = False
    TxtOutrosDescontos.Enabled = False
    TxtSegFrete.Enabled = False
    TxtDesconto.Enabled = False
    TxtDespAces.Enabled = False
    TxtBaseIpi.Enabled = False
    TxtBaseIcms.Enabled = False
    TxtBaseIcmsSt.Enabled = False
    TxtIcmsSt.Enabled = False
    TxtBaseIcmsDevSt.Enabled = False
    TxtIcmsDevSt.Enabled = False
    TxtVrServicos.Enabled = False
    TxtVrIss.Enabled = False
    TxtValorContabil.Enabled = False
    TxtValorTotal.Enabled = False
    TxtValorGlobal.Enabled = False
    TxtTipoMovimento.Enabled = False
    TxtCfop.Enabled = False
    '****************************************************************************************************************************
    '********************************************* PRODUTO 2 ********************************************************************
    '****************************************************************************************************************************
    TxtFreteItem.Enabled = False
    TxtDescontoItem.Enabled = False
    FraProduto.Enabled = False
    TxtPesoLiquido.Enabled = False
    TxtPesoBruto.Enabled = False
    TxtVolume.Enabled = False
    TxtNumero.Enabled = False
    '****************************************************************************************************************************
    '********************************************* PARCELA 3 ********************************************************************
    '****************************************************************************************************************************
    FraParcela.Enabled = False
    TxtLocal.Enabled = False
    TxtDataBaseFatura.Enabled = False
    TxtFormaPgto.Enabled = False
    TxtParcelaCalcular.Enabled = False
    '****************************************************************************************************************************
    '********************************************* OBSERVACAO 4 *****************************************************************
    '****************************************************************************************************************************
    TxtObservacao.Enabled = False
    TxtDescricaoComplementar.Enabled = False
    TxtDescricaoComplementarOk.Enabled = False
    TxtConferidoOk.Enabled = False
    TxtEmitidoOk.Enabled = False
    TxtBoletoOk.Enabled = False
    TxtFaturaOk.Enabled = False
    TxtGemsOK.Enabled = False
    TxtReceberOk.Enabled = False
    TxtDuplicataOk.Enabled = False
    TxtCanceladoOk.Enabled = False
    '****************************************************************************************************************************
    '********************************************* FISCAIS 5 ********************************************************************
    '****************************************************************************************************************************
    FraFiscais.Enabled = False
    TxtFiscaisCalcular.Enabled = False
    TxtRegFiscal.Enabled = False
    '****************************************************************************************************************************
    '********************************************* COMISSAO 6 *******************************************************************
    '****************************************************************************************************************************
    FraComissao.Enabled = False
    TxtComissaoCalcular.Enabled = False
    '****************************************************************************************************************************
    '********************************************* SERVICOS 7 *******************************************************************
    '****************************************************************************************************************************
    FraServicoPrincipal.Enabled = False
    '****************************************************************************************************************************
    '********************************************* OBS.FISCAL 8 *****************************************************************
    '****************************************************************************************************************************
    FraObsFiscalTab.Enabled = False
End Sub
Private Sub Ler_Tabela()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    SQL = "SELECT * FROM VendaPedido WHERE Registro = " + MSqlStr(TblVendaPedido("Registro"))
    Set TblVendaPedidoAux = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    If Not (IsNull(TblVendaPedidoAux("BloqueioFinal"))) Then LblBloqueio.Visible = True
    '****************************************************************************************************************************
    If Not (IsNull(TblVendaPedidoAux("Registro"))) Then TxtRegistro = TblVendaPedidoAux("Registro") Else TxtRegistro = ""
    If Not (IsNull(TblVendaPedidoAux("DataPedido"))) Then TxtDataPedido = TblVendaPedidoAux("DataPedido") Else TxtDataPedido = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    If Not (IsNull(TblVendaPedidoAux("Empresa"))) Then TxtEmpresa = TblVendaPedidoAux("Empresa") Else TxtEmpresa = ""
    If Not (IsNull(TblVendaPedidoAux("EmitidoOk"))) Then TxtEmitidoOk = TblVendaPedidoAux("EmitidoOk") Else TxtEmitidoOk = ""
    If Not (IsNull(TblVendaPedidoAux("BoletoOk"))) Then TxtBoletoOk = TblVendaPedidoAux("BoletoOk") Else TxtBoletoOk = ""
    If Not (IsNull(TblVendaPedidoAux("Serie"))) Then TxtSerie = TblVendaPedidoAux("Serie") Else TxtSerie = ""
    If Not (IsNull(TblVendaPedidoAux("Nota"))) Then TxtNota = TblVendaPedidoAux("Nota") Else TxtNota = ""
    If Not (IsNull(TblVendaPedidoAux("ContabilCalcular"))) Then TxtContabilCalcular = TblVendaPedidoAux("ContabilCalcular") Else TxtContabilCalcular = ""
    If Not (IsNull(TblVendaPedidoAux("Destinatario"))) Then TxtDestinatario = TblVendaPedidoAux("Destinatario") Else TxtDestinatario = ""
    '****************************************************************************************************************************
    If Not (IsNull(TblVendaPedidoAux("CepEntr"))) Then CepEntr = Trim(TblVendaPedidoAux("CepEntr")) Else CepEntr = ""
    If Not (IsNull(TblVendaPedidoAux("EnderecoEntr"))) Then EnderecoEntr = Trim(TblVendaPedidoAux("EnderecoEntr")) Else EnderecoEntr = ""
    If Not (IsNull(TblVendaPedidoAux("BairroEntr"))) Then BairroEntr = Trim(TblVendaPedidoAux("BairroEntr")) Else BairroEntr = ""
    If Not (IsNull(TblVendaPedidoAux("NumeroEntr"))) Then NumeroEntr = Trim(TblVendaPedidoAux("NumeroEntr")) Else NumeroEntr = ""
    '****************************************************************************************************************************
    If Not (IsNull(TblVendaPedidoAux("Transportador"))) Then TxtTransportador = TblVendaPedidoAux("Transportador") Else TxtTransportador = ""
    If Not (IsNull(TblVendaPedidoAux("Placa"))) Then TxtPlaca = TblVendaPedidoAux("Placa") Else TxtPlaca = ""
    If Not (IsNull(TblVendaPedidoAux("Frete"))) Then TxtFrete = TblVendaPedidoAux("Frete") Else TxtFrete = ""
    If Not (IsNull(TblVendaPedidoAux("Associado"))) Then TxtAssociado = TblVendaPedidoAux("Associado") Else TxtAssociado = ""
    If Not (IsNull(TblVendaPedidoAux("Condicao"))) Then TxtCondicao = TblVendaPedidoAux("Condicao") Else TxtCondicao = ""
    If Not (IsNull(TblVendaPedidoAux("Comissao"))) Then MascTip = "99#,###": MascCpo = TblVendaPedidoAux("Comissao"): Mascara: TxtComissao = MascRet
    If Not (IsNull(TblVendaPedidoAux("DocVinculo"))) Then TxtDocVinculo = TblVendaPedidoAux("DocVinculo") Else TxtDocVinculo = ""
    If Not (IsNull(TblVendaPedidoAux("Prazo"))) Then TxtPrazo = TblVendaPedidoAux("Prazo") Else TxtPrazo = ""
    If Not (IsNull(TblVendaPedidoAux("UsuarioCadastro"))) Then TxtUsuarioCadastro = TblVendaPedidoAux("UsuarioCadastro") Else TxtUsuarioCadastro = ""
    If Not (IsNull(TblVendaPedidoAux("DataMovimento"))) Then TxtDataMovimento = TblVendaPedidoAux("DataMovimento") Else TxtDataMovimento = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    If Not (IsNull(TblVendaPedidoAux("EntSai"))) Then TxtEntSai = TblVendaPedidoAux("EntSai") Else TxtEntSai = ""
    If Not (IsNull(TblVendaPedidoAux("Ipi"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaPedidoAux("Ipi"): Mascara: TxtIpi = MascRet
    If Not (IsNull(TblVendaPedidoAux("Icms"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaPedidoAux("Icms"): Mascara: TxtIcms = MascRet
    If Not (IsNull(TblVendaPedidoAux("OutrosDescontos"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaPedidoAux("OutrosDescontos"): Mascara: TxtOutrosDescontos = MascRet
    If Not (IsNull(TblVendaPedidoAux("SegFrete"))) Then MascTip = "99999999999#,##": MascCpo = TblVendaPedidoAux("SegFrete"): Mascara: TxtSegFrete = MascRet
    If Not (IsNull(TblVendaPedidoAux("Desconto"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaPedidoAux("Desconto"): Mascara: TxtDesconto = MascRet
    If Not (IsNull(TblVendaPedidoAux("DespAces"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaPedidoAux("DespAces"): Mascara: TxtDespAces = MascRet
    If Not (IsNull(TblVendaPedidoAux("BaseIpi"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaPedidoAux("BaseIpi"): Mascara: TxtBaseIpi = MascRet
    If Not (IsNull(TblVendaPedidoAux("BaseIcms"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaPedidoAux("BaseIcms"): Mascara: TxtBaseIcms = MascRet
    If Not (IsNull(TblVendaPedidoAux("BaseIcmsSt"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaPedidoAux("BaseIcmsSt"): Mascara: TxtBaseIcmsSt = MascRet
    If Not (IsNull(TblVendaPedidoAux("IcmsSt"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaPedidoAux("IcmsSt"): Mascara: TxtIcmsSt = MascRet
    If Not (IsNull(TblVendaPedidoAux("BaseIcmsDevSt"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaPedidoAux("BaseIcmsDevSt"): Mascara: TxtBaseIcmsDevSt = MascRet
    If Not (IsNull(TblVendaPedidoAux("IcmsDevSt"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaPedidoAux("IcmsDevSt"): Mascara: TxtIcmsDevSt = MascRet
    If Not (IsNull(TblVendaPedidoAux("VrServicos"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaPedidoAux("VrServicos"): Mascara: TxtVrServicos = MascRet
    If Not (IsNull(TblVendaPedidoAux("VrIss"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaPedidoAux("VrIss"): Mascara: TxtVrIss = MascRet
    If Not (IsNull(TblVendaPedidoAux("ValorContabil"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaPedidoAux("ValorContabil"): Mascara: TxtValorContabil = MascRet
    If Not (IsNull(TblVendaPedidoAux("ValorTotal"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaPedidoAux("ValorTotal"): Mascara: TxtValorTotal = MascRet
    If Not (IsNull(TblVendaPedidoAux("ValorGlobal"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaPedidoAux("ValorGlobal"): Mascara: TxtValorGlobal = MascRet
    If Not (IsNull(TblVendaPedidoAux("TipoMovimento"))) Then TxtTipoMovimento = TblVendaPedidoAux("TipoMovimento") Else TxtTipoMovimento = ""
    If Not (IsNull(TblVendaPedidoAux("Cfop"))) Then TxtCfop = TblVendaPedidoAux("Cfop") Else TxtCfop = ""
    Registro = TxtRegistro
    '****************************************************************************************************************************
    '********************************************* PRODUTO 2 ********************************************************************
    '****************************************************************************************************************************
    If Not (IsNull(TblVendaPedidoAux("FreteItem"))) Then TxtFreteItem = TblVendaPedidoAux("FreteItem") Else TxtFreteItem = ""
    If Not (IsNull(TblVendaPedidoAux("DescontoItem"))) Then TxtDescontoItem = TblVendaPedidoAux("DescontoItem") Else TxtDescontoItem = ""
    If Not (IsNull(TblVendaPedidoAux("PesoLiquido"))) Then MascTip = "99999999#,###": MascCpo = TblVendaPedidoAux("PesoLiquido"): Mascara: TxtPesoLiquido = MascRet
    If Not (IsNull(TblVendaPedidoAux("PesoBruto"))) Then MascTip = "99999999#,###": MascCpo = TblVendaPedidoAux("PesoBruto"): Mascara: TxtPesoBruto = MascRet
    If Not (IsNull(TblVendaPedidoAux("Volume"))) Then MascTip = "99999999#": MascCpo = TblVendaPedidoAux("Volume"): Mascara: TxtVolume = MascRet
    If Not (IsNull(TblVendaPedidoAux("Numero"))) Then MascTip = "99999#": MascCpo = TblVendaPedidoAux("Numero"): Mascara: TxtNumero = MascRet
    '****************************************************************************************************************************
    '********************************************* PARCELA 3 ********************************************************************
    '****************************************************************************************************************************
    If Not (IsNull(TblVendaPedidoAux("Local"))) Then TxtLocal = TblVendaPedidoAux("Local") Else TxtLocal = ""
    If Not (IsNull(TblVendaPedidoAux("DataBaseFatura"))) Then TxtDataBaseFatura = TblVendaPedidoAux("DataBaseFatura") Else TxtDataBaseFatura = TxtDataPedido
    If Not (IsNull(TblVendaPedidoAux("FormaPgto"))) Then TxtFormaPgto = TblVendaPedidoAux("FormaPgto") Else TxtFormaPgto = ""
    If Not (IsNull(TblVendaPedidoAux("ParcelaCalcular"))) Then TxtParcelaCalcular = TblVendaPedidoAux("ParcelaCalcular") Else TxtParcelaCalcular = ""
    LblNavegacaoDescricao
    '****************************************************************************************************************************
    '********************************************* OBSERVACAO 4 *****************************************************************
    '****************************************************************************************************************************
    If Not (IsNull(TblVendaPedidoAux("Observacao"))) Then TxtObservacao = TblVendaPedidoAux("Observacao") Else TxtObservacao = ""
    If Not (IsNull(TblVendaPedidoAux("DescricaoComplementar"))) Then TxtDescricaoComplementar = TblVendaPedidoAux("DescricaoComplementar") Else TxtDescricaoComplementar = ""
    If Not (IsNull(TblVendaPedidoAux("DescricaoComplementarOk"))) Then TxtDescricaoComplementarOk = TblVendaPedidoAux("DescricaoComplementarOk") Else TxtDescricaoComplementarOk = ""
    If Not (IsNull(TblVendaPedidoAux("Complemento"))) Then TxtComplemento = TblVendaPedidoAux("Complemento") Else TxtComplemento = ""
    If Not (IsNull(TblVendaPedidoAux("ConferidoOk"))) Then TxtConferidoOk = TblVendaPedidoAux("ConferidoOk") Else TxtConferidoOk = ""
    If Not (IsNull(TblVendaPedidoAux("FaturaOk"))) Then TxtFaturaOk = TblVendaPedidoAux("FaturaOk") Else TxtFaturaOk = ""
    If Not (IsNull(TblVendaPedidoAux("EstoqueOk"))) Then TxtEstoqueOk = TblVendaPedidoAux("EstoqueOk") Else TxtEstoqueOk = ""
    If Not (IsNull(TblVendaPedidoAux("ReceberOk"))) Then TxtReceberOk = TblVendaPedidoAux("ReceberOk") Else TxtReceberOk = ""
    If Not (IsNull(TblVendaPedidoAux("DuplicataOk"))) Then TxtDuplicataOk = TblVendaPedidoAux("DuplicataOk") Else TxtDuplicataOk = ""
    If Not (IsNull(TblVendaPedidoAux("CanceladoOk"))) Then TxtCanceladoOk = TblVendaPedidoAux("CanceladoOk") Else TxtCanceladoOk = ""
    If Not (IsNull(TblVendaPedidoAux("BloqueioFinal"))) Then TxtBloqueioFinal = TblVendaPedidoAux("BloqueioFinal") Else TxtBloqueioFinal = ""
    If Not (IsNull(TblVendaPedidoAux("GemsOk"))) Then TxtGemsOK = TblVendaPedidoAux("GemsOk") Else TxtGemsOK = ""
    FormatarPres = ""
    If TxtDescricaoComplementarOk = "X" Or TxtComplemento = "X" Then
        TxtDescricaoComplementar.Visible = True
        CmBuscarProduto.Visible = True
        TxtBaseIcmsSt.Locked = False
        TxtIcmsSt.Locked = False
        TxtBaseIcmsDevSt.Locked = False
        TxtIcmsDevSt.Locked = False
        TxtBaseIcms.Locked = False
        TxtIcms.Locked = False
        TxtValorTotal.Locked = False
    Else
        TxtDescricaoComplementar.Visible = False
        CmBuscarProduto.Visible = False
        TxtBaseIcmsSt.Locked = True
        TxtIcmsSt.Locked = True
        TxtBaseIcmsDevSt.Locked = True
        TxtIcmsDevSt.Locked = True
        TxtBaseIcms.Locked = True
        TxtIcms.Locked = True
        TxtValorTotal.Locked = True
    End If
    '****************************************************************************************************************************
    '********************************************* FISCAIS 5 ********************************************************************
    '****************************************************************************************************************************
    If Not (IsNull(TblVendaPedidoAux("FiscaisCalcular"))) Then TxtFiscaisCalcular = TblVendaPedidoAux("FiscaisCalcular") Else TxtFiscaisCalcular = ""
    If Not (IsNull(TblVendaPedidoAux("RegFiscal"))) Then TxtRegFiscal = TblVendaPedidoAux("RegFiscal") Else TxtRegFiscal = ""
    '****************************************************************************************************************************
    '********************************************* COMISSAO 6 *******************************************************************
    '****************************************************************************************************************************
    If Not (IsNull(TblVendaPedidoAux("ComissaoCalcular"))) Then TxtComissaoCalcular = TblVendaPedidoAux("ComissaoCalcular") Else TxtComissaoCalcular = ""
    '****************************************************************************************************************************
    TxtComissaoCalcular.Locked = False
    TxtComissaoCalcular.Enabled = False
    If TxtComissaoCalcular = "R" Then
        TxtComissaoCalcular.Locked = True
        TxtComissaoCalcular.Enabled = True
    End If
    '****************************************************************************************************************************
    '********************************************* OBS.FISCAL 8 *****************************************************************
    '****************************************************************************************************************************
    If Not (IsNull(TblVendaPedidoAux("ObservacaoFiscal"))) Then TxtObservacaoFiscal = TblVendaPedidoAux("ObservacaoFiscal") Else TxtObservacaoFiscal = ""
    If Not (IsNull(TblVendaPedidoAux("ObservacaoDecreto"))) Then TxtObservacaoDecreto = TblVendaPedidoAux("ObservacaoDecreto") Else TxtObservacaoDecreto = ""
    '****************************************************************************************************************************
    DescricaoEmpresa
    DescricaoAssociado
    DescricaoStatus
    DescricaoDestinatario
    DescricaoTransportador
    DescricaoTipoMovimento
    DescricaoCfop
    DescricaoFormaPgto
    DescricaoLocal
    '****************************************************************************************************************************
    CriarTabelaTmp
    '****************************************************************************************************************************
    '********************************************* AJUSTA DECRETO ***************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT ROWID,Produto FROM VendaPedidoItemTmp WHERE Decreto IS NULL"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '********************************************************************************************************************
            If TipoOracle = "INDUSTRIA" And InStr(LblDestinatarioDescricao, " P:F ") <> 0 Then
               DecretoCodigo = "0500"
            Else
               DecretoCodigo = Vinculo_ProdutoDecreto(TblCons("Produto"), TxtDataPedido)
            End If
            '********************************************************************************************************************
            SQL = " UPDATE VendaPedidoItemTmp SET " + Chr(13)
            SQL = SQL + " Decreto = " + MSqlStr(DecretoCodigo) + Chr(13)
            SQL = SQL + " WHERE  ROWID = " + MSqlStr(TblCons("ROWID"))
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            Set TblConsTot = Nothing
            TblCons.MoveNext
        Wend
        DisplayProduto
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Set TblVendaPedidoAux = Nothing
    '****************************************************************************************************************************
    If TxtDescricaoComplementarOk = "X" Or TxtComplemento = "X" Then
        TxtDescricaoComplementar.Visible = True
        CmBuscarProduto.Visible = True
    Else
        TxtDescricaoComplementar.Visible = False
        CmBuscarProduto.Visible = False
    End If
    '****************************************************************************************************************************
     DataBaseFatura = TxtDataBaseFatura
    '****************************************************************************************************************************
1000
    If TxtCanceladoOk = "X" Then
        SQL = " UPDATE VendaPedidoFiscaisTmp SET "
        SQL = SQL + " Aliquota = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " IcmsBase = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IcmsST = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IcmsIsento = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IcmsOutras = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IcmsImposto = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiBase = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiIsento = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiOutras = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiCredito = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiImposto = " + MSqlStr("0") + " " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedidoFiscaisTmp WHERE ROWiD NOT IN (SELECT ROWID FROM VendaPedidoFiscaisTmp WHERE ROWNUM = 1)"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        TxtSegFrete = ""
        TxtDespAces = ""
        TxtDesconto = ""
        TxtBaseIcms = ""
        TxtBaseIcmsSt = ""
        TxtIcms = ""
        TxtBaseIcmsDevSt = ""
        TxtIpi = ""
        TxtIcmsSt = ""
        TxtIcmsDevSt = ""
        TxtVrServicos = ""
        TxtVrIss = ""
        TxtOutrosDescontos = ""
        TxtValorContabil = ""
        TxtValorTotal = ""
        TxtValorGlobal = ""
        TxtContabilCalcular = ""
        TxtFiscaisCalcular = ""
        DisplayFiscais
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CriarTabelaTmp()
    '****************************************************************************************************************************
    '********************************************* PRODUTO 2 ********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE VendaPedidoItemTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO VendaPedidoItemTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaPedidoItem " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT Produto FROM VendaPedidoItemTmp GROUP BY Produto HAVING COUNT(*) > 1 "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " SUM(Quantidade) AS Quantidade," + Chr(13)
            SQL = SQL + " SUM(SegFrete) AS SegFrete," + Chr(13)
            SQL = SQL + " SUM(Desconto) AS Desconto," + Chr(13)
            SQL = SQL + " SUM(BaseIpi) AS BaseIpi," + Chr(13)
            SQL = SQL + " SUM(BaseIcms) AS BaseIcms," + Chr(13)
            SQL = SQL + " SUM(Volume) AS Volume," + Chr(13)
            SQL = SQL + " SUM(Custo) AS Custo," + Chr(13)
            SQL = SQL + " SUM(Total) AS Total," + Chr(13)
            SQL = SQL + " SUM(BaseST) AS BaseST," + Chr(13)
            SQL = SQL + " SUM(ValorST) AS ValorST," + Chr(13)
            SQL = SQL + " SUM(ValorIpi) AS ValorIpi" + Chr(13)
            SQL = SQL + " FROM  VendaPedidoItemTmp " + Chr(13)
            SQL = SQL + " WHERE Produto = " + MSqlStr(TblCons("Produto"))
            Set TblConsTot = AbreTabela.SqlSELECT(SQL)
            '******************************************************************************************************************
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " ROWID" + Chr(13)
            SQL = SQL + " FROM  VendaPedidoItemTmp " + Chr(13)
            SQL = SQL + " WHERE Produto = " + MSqlStr(TblCons("Produto"))
            Set TblConsDup = AbreTabela.SqlSELECT(SQL)
            TblConsDup.MoveFirst
            TblConsDup.MoveNext
            While Not (TblConsDup.EOF)
                SQL = "DELETE VendaPedidoItemTmp WHERE ROWID = " + MSqlStr(TblConsDup("ROWID"))
                AbreTabela.SqlSELECT (SQL)
                TblConsDup.MoveNext
            Wend
            Set TblConsDup = Nothing
            '******************************************************************************************************************
            SQL = " UPDATE VendaPedidoItemTmp SET " + Chr(13)
            SQL = SQL + " Quantidade = " + MSqlNum(TblConsTot("Quantidade")) + "," + Chr(13)
            SQL = SQL + " SegFrete = " + MSqlNum(TblConsTot("SegFrete")) + "," + Chr(13)
            SQL = SQL + " Desconto = " + MSqlNum(TblConsTot("Desconto")) + "," + Chr(13)
            SQL = SQL + " BaseIpi = " + MSqlNum(TblConsTot("BaseIpi")) + "," + Chr(13)
            SQL = SQL + " BaseIcms = " + MSqlNum(TblConsTot("BaseIcms")) + "," + Chr(13)
            SQL = SQL + " Volume = " + MSqlNum(TblConsTot("Volume")) + "," + Chr(13)
            SQL = SQL + " Custo = " + MSqlNum(TblConsTot("Custo")) + "," + Chr(13)
            SQL = SQL + " Total = " + MSqlNum(TblConsTot("Total")) + "," + Chr(13)
            SQL = SQL + " BaseST = " + MSqlNum(TblConsTot("BaseST")) + "," + Chr(13)
            SQL = SQL + " ValorST = " + MSqlNum(TblConsTot("ValorST")) + "," + Chr(13)
            SQL = SQL + " ValorIpi = " + MSqlNum(TblConsTot("ValorIpi")) + " " + Chr(13)
            SQL = SQL + " WHERE Produto = " + MSqlStr(TblCons("Produto"))
            AbreTabela.SqlSELECT (SQL)
            '******************************************************************************************************************
            Set TblConsTot = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " UPDATE VendaPedidoItemTmp SET " + Chr(13)
    SQL = SQL + " ValorIpi = NVL(BaseIpi,0) * NVL(Ipi,0) / 100 " + Chr(13)
    SQL = SQL + " WHERE NVL(ValorIpi,0) = 0"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE VendaPedidoItemTmp SET " + Chr(13)
    SQL = SQL + " CodOficial = DECODE (CodOficial,NULL,Produto,CodOficial)" + Chr(13)
    SQL = SQL + " WHERE CodOficial IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* PARCELA 3 ********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE VendaPedidoParcelaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO VendaPedidoParcelaTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaPedidoParcela " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* FISCAIS 6 ********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE VendaPedidoFiscaisTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO  VendaPedidoFiscaisTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaPedidoFiscais " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* COMISSAO *********************************************************************
    '****************************************************************************************************************************
    SQL = "UPDATE VendaPedidoComissao SET "
    SQL = SQL + " Total = TRUNC(Total * 100) / 100 ," + Chr(13)
    SQL = SQL + " TotalVenda = TRUNC(TotalVenda * 100) / 100  " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE VendaPedidoComissaoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO VendaPedidoComissaoTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaPedidoComissao " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* SERVICO **********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE VendaPedidoServTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO VendaPedidoServTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaPedidoServ " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DisplayProduto
    DisplayParcela
    DisplayFiscais
    DisplayServico
End Sub
Private Sub Gravar_Tabela()
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    If Opcao <> "R" Then
        If TxtDataPedido = "" Then TabNavegacao.Tab = 0: TxtDataPedido.SetFocus: GoTo ExitSub
        If TxtEmpresa = "" Then TabNavegacao.Tab = 0: TxtEmpresa.SetFocus: GoTo ExitSub
        If TxtDestinatario = "" Then TabNavegacao.Tab = 0: TxtDestinatario.SetFocus: GoTo ExitSub
        If TxtTransportador = "" Then TabNavegacao.Tab = 0: TxtTransportador.SetFocus: GoTo ExitSub
        If TxtAssociado = "" Then TabNavegacao.Tab = 0: TxtAssociado.SetFocus: GoTo ExitSub
        If TxtFrete = "" Then TabNavegacao.Tab = 0: TxtFrete.SetFocus: GoTo ExitSub
        If TxtUsuarioCadastro = "" Then TabNavegacao.Tab = 0: TxtUsuarioCadastro.SetFocus: GoTo ExitSub
        If TxtDataMovimento = "" Then TabNavegacao.Tab = 0: TxtDataMovimento.SetFocus: GoTo ExitSub
        If TxtEntSai = "" Then TabNavegacao.Tab = 0: TxtEntSai.SetFocus: GoTo ExitSub
        If TxtTipoMovimento = "" Then TabNavegacao.Tab = 0: TxtTipoMovimento.SetFocus: GoTo ExitSub
        If TxtCfop = "" Then TabNavegacao.Tab = 0: TxtCfop.SetFocus: GoTo ExitSub
        If TxtFormaPgto = "" Then TabNavegacao.Tab = 1: TxtFormaPgto.SetFocus: GoTo ExitSub
    End If
    '****************************************************************************************************************************
    If TxtComissaoCalcular = "" Then
        SQL = "DELETE VendaComissaoCtaAssPro WHERE Pedido =" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    If LblBloqueio.Visible = True And Dba = False Then
        MsgBox Chr(13) + "     NADA ALTERADO !!!", vbCritical, "REGISTRO COM BLOQUEIO FINAL"
        GoTo ExitSub
    End If
    '****************************************************************************************************************************
    If TxtNota <> "" And Dba = False And Opcao <> "R" And Fisco = False Then
        MsgBox Chr(13) + "     NADA ALTERADO !!!", vbCritical, "REGISTRO COM NOTA EMITIDA"
        GoTo ExitSub
    End If
    If TxtCanceladoOk = "X" Then
        SQL = " UPDATE VendaPedidoFiscaisTmp SET "
        SQL = SQL + " Aliquota = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " IcmsBase = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IcmsST = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IcmsIsento = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IcmsOutras = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IcmsImposto = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiBase = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiIsento = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiOutras = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiCredito = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiImposto = " + MSqlStr("0") + " " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " DELETE VendaPedidoFiscaisTmp WHERE ROWiD NOT IN (SELECT ROWID FROM VendaPedidoFiscaisTmp WHERE ROWNUM = 1)"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        TxtSegFrete = ""
        TxtDespAces = ""
        TxtDesconto = ""
        TxtBaseIcms = ""
        TxtBaseIcmsSt = ""
        TxtIcms = ""
        TxtBaseIcmsDevSt = ""
        TxtIpi = ""
        TxtIcmsSt = ""
        TxtIcmsDevSt = ""
        TxtVrServicos = ""
        TxtVrIss = ""
        TxtOutrosDescontos = ""
        TxtValorContabil = ""
        TxtValorTotal = ""
        TxtValorGlobal = ""
        TxtContabilCalcular = ""
        TxtFiscaisCalcular = ""
    End If
    If Opcao = "D" Then
        TxtDataMovimento = ""
        TxtNota = ""
        TxtSerie = ""
        TxtEmitidoOk = ""
        TxtFaturaOk = ""
        TxtReceberOk = ""
        TxtDuplicataOk = ""
        TxtBoletoOk = ""
        TxtEstoqueOk = ""
        TxtBloqueioFinal = ""
        TxtCanceladoOk = ""
        TxtBloqueioFinal = ""
        TxtGemsOK = ""
    End If
    '****************************************************************************************************************************
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "################"
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "DataPedido": CpoTxt(NCpo) = TxtDataPedido: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "DataMovimento": CpoTxt(NCpo) = TxtDataMovimento: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "EntSai": CpoTxt(NCpo) = TxtEntSai: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Condicao": CpoTxt(NCpo) = TxtCondicao: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Comissao": CpoTxt(NCpo) = TxtComissao: CpoMas(NCpo) = "99#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "EmitidoOk": CpoTxt(NCpo) = TxtEmitidoOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "BoletoOk": CpoTxt(NCpo) = TxtBoletoOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Serie": CpoTxt(NCpo) = TxtSerie: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: Cpo(NCpo) = "Nota": CpoTxt(NCpo) = TxtNota: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "ContabilCalcular": CpoTxt(NCpo) = TxtContabilCalcular: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Destinatario": CpoTxt(NCpo) = TxtDestinatario: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "CepEntr": CpoTxt(NCpo) = CepEntr: CpoMas(NCpo) = "########"
    NCpo = NCpo + 1: Cpo(NCpo) = "EnderecoEntr": CpoTxt(NCpo) = EnderecoEntr: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "BairroEntr": CpoTxt(NCpo) = BairroEntr: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "NumeroEntr": CpoTxt(NCpo) = NumeroEntr: CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: Cpo(NCpo) = "Transportador": CpoTxt(NCpo) = TxtTransportador: CpoMas(NCpo) = "#####-#/###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Placa": CpoTxt(NCpo) = TxtPlaca: CpoMas(NCpo) = "A10"
    NCpo = NCpo + 1: Cpo(NCpo) = "Frete": CpoTxt(NCpo) = TxtFrete: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Associado": CpoTxt(NCpo) = TxtAssociado: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "DocVinculo": CpoTxt(NCpo) = TxtDocVinculo: CpoMas(NCpo) = "A10"
    NCpo = NCpo + 1: Cpo(NCpo) = "Prazo": CpoTxt(NCpo) = TxtPrazo: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ipi": CpoTxt(NCpo) = TxtIpi: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = TxtIcms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "OutrosDescontos": CpoTxt(NCpo) = TxtOutrosDescontos: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "SegFrete": CpoTxt(NCpo) = TxtSegFrete: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = TxtDesconto: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DespAces": CpoTxt(NCpo) = TxtDespAces: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIpi": CpoTxt(NCpo) = TxtBaseIpi: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = TxtBaseIcms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcmsSt": CpoTxt(NCpo) = TxtBaseIcmsSt: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsSt": CpoTxt(NCpo) = TxtIcmsSt: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcmsDevSt": CpoTxt(NCpo) = TxtBaseIcmsDevSt: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsDevSt": CpoTxt(NCpo) = TxtIcmsDevSt: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VrServicos": CpoTxt(NCpo) = TxtVrServicos: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VrIss": CpoTxt(NCpo) = TxtVrIss: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = TxtValorContabil: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = TxtValorTotal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorGlobal": CpoTxt(NCpo) = TxtValorGlobal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TxtTipoMovimento: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = TxtCfop: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = TxtUsuarioCadastro: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "BloqueioFinal": CpoTxt(NCpo) = TxtBloqueioFinal: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "GemsOk": CpoTxt(NCpo) = TxtGemsOK: CpoMas(NCpo) = "A1"
    '****************************************************************************************************************************
    '********************************************* PRODUTO 2 ********************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "FreteItem": CpoTxt(NCpo) = TxtFreteItem: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "DescontoItem": CpoTxt(NCpo) = TxtDescontoItem: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "PesoLiquido": CpoTxt(NCpo) = TxtPesoLiquido: CpoMas(NCpo) = "99999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "PesoBruto": CpoTxt(NCpo) = TxtPesoBruto: CpoMas(NCpo) = "99999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Volume": CpoTxt(NCpo) = TxtVolume: CpoMas(NCpo) = "99999999#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Numero": CpoTxt(NCpo) = TxtNumero: CpoMas(NCpo) = "999999#"
    '****************************************************************************************************************************
    '********************************************* PARCELA 3 ********************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "DataBaseFatura": CpoTxt(NCpo) = TxtDataBaseFatura: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "FormaPgto": CpoTxt(NCpo) = TxtFormaPgto: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Local": CpoTxt(NCpo) = TxtLocal: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ParcelaCalcular": CpoTxt(NCpo) = TxtParcelaCalcular: CpoMas(NCpo) = "A1"
    '****************************************************************************************************************************
    '********************************************* OBSERVACAO 4 *****************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A255"
    NCpo = NCpo + 1: Cpo(NCpo) = "DescricaoComplementar": CpoTxt(NCpo) = TxtDescricaoComplementar: CpoMas(NCpo) = "A2048"
    NCpo = NCpo + 1: Cpo(NCpo) = "DescricaoComplementarOk": CpoTxt(NCpo) = TxtDescricaoComplementarOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Complemento": CpoTxt(NCpo) = TxtComplemento: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = TxtConferidoOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "FaturaOk": CpoTxt(NCpo) = TxtFaturaOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "EstoqueOk": CpoTxt(NCpo) = TxtEstoqueOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "ReceberOk": CpoTxt(NCpo) = TxtReceberOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "DuplicataOk": CpoTxt(NCpo) = TxtDuplicataOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "CanceladoOk": CpoTxt(NCpo) = TxtCanceladoOk: CpoMas(NCpo) = "A1"
    '****************************************************************************************************************************
    '********************************************* FISCAIS 5 ********************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "FiscaisCalcular": CpoTxt(NCpo) = TxtFiscaisCalcular: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "RegFiscal": CpoTxt(NCpo) = TxtRegFiscal: CpoMas(NCpo) = "##########"
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '********************************************* COMISSAO 6 *******************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "ComissaoCalcular": CpoTxt(NCpo) = TxtComissaoCalcular: CpoMas(NCpo) = "A1"
    '****************************************************************************************************************************
    '********************************************* OBS.FISCAL 8 *****************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "ObservacaoFiscal": CpoTxt(NCpo) = TxtObservacaoFiscal: CpoMas(NCpo) = "A512"
    NCpo = NCpo + 1: Cpo(NCpo) = "ObservacaoDecreto": CpoTxt(NCpo) = TxtObservacaoDecreto: CpoMas(NCpo) = "A512"
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "D") Then
        '****************************************************************************************************************************
        '********************************************* PRODUTO **********************************************************************
        '****************************************************************************************************************************
        SQL = "DELETE VendaPedidoItem WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '********************************************* PARCELA **********************************************************************
        '****************************************************************************************************************************
        SQL = "DELETE VendaPedidoParcela WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '********************************************* FISCAIS **********************************************************************
        '****************************************************************************************************************************
        SQL = "DELETE VendaPedidoFiscais WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '********************************************* COMISSAO *********************************************************************
        '****************************************************************************************************************************
        SQL = "DELETE VendaPedidoComissao WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '********************************************* SERVICO **********************************************************************
        '****************************************************************************************************************************
        SQL = "DELETE VendaPedidoServ WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    '********************************************* AJUSTANDO IMPOSTOS ***********************************************************
    '****************************************************************************************************************************
    SQL = "UPDATE VendaPedidoFiscaisTmp SET "
    SQL = SQL + " IcmsImposto = TRUNC(IcmsBase * Aliquota + .5)/100 ,"
    SQL = SQL + " IpiImposto = TRUNC(IpiCredito * 100 + .5)/100"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE VendaPedidoParcelaTmp SET "
    SQL = SQL + " ReceberOk = " + MSqlStr(TxtReceberOk)
    If TxtDuplicataOk = "" Then
        SQL = SQL + " ,Duplicata = " + MSqlStr("")
    End If
    If TxtBoletoOk = "" Then
        SQL = SQL + " ,Boleto = " + MSqlStr("")
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        '****************************************************************************************************************************
        '********************************************* ORCAMENTO ********************************************************************
        '****************************************************************************************************************************
        If TabelaExiste("VendaOrc") = True Then
            SQL = "SELECT Registro FROM VendaOrc WHERE Pedido = " + MSqlStr(TxtRegistro)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                SQL = "DELETE VendaOrcVencimento WHERE Registro = " + MSqlStr(TblCons("Registro"))
                AbreTabela.SqlSELECT (SQL)
                '************************************************************************************************************************
                SQL = "DELETE VendaOrcItem WHERE Registro = " + MSqlStr(TblCons("Registro"))
                AbreTabela.SqlSELECT (SQL)
                '************************************************************************************************************************
                SQL = "DELETE VendaOrcSubItem WHERE Registro = " + MSqlStr(TblCons("Registro"))
                AbreTabela.SqlSELECT (SQL)
                '************************************************************************************************************************
                SQL = "DELETE VendaOrc WHERE Registro = " + MSqlStr(TblCons("Registro"))
                AbreTabela.SqlSELECT (SQL)
                '************************************************************************************************************************
            End If
            Set TblCons = Nothing
        End If
        '************************************************************************************************************************
        SQL = "DELETE VendaPedido WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Or Opcao = "D" Then
        MultReg = TxtRegistro
        Screen.MousePointer = vbHourglass
        SQL = "SELECT Max(Registro) AS Registro FROM VendaPedido"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblCons("Registro")) Then
            TxtRegistro = EmpresaBasica + "000001"
        Else
            TxtRegistro = CStr(Val(TblCons("Registro")) + 1)
        End If
        Set TblCons = Nothing
        TxtRegistro = PFormat(TxtRegistro, "################")
        CpoTxt(1) = TxtRegistro
        '************************************************************************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        '************************************************************************************************************************
10
        SQL = "SELECT * FROM VendaPedido WHERE Registro = " + MSqlStr(TxtRegistro)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            TxtRegistro = CStr(Val(TxtRegistro) + 1)
            TxtRegistro = PFormat(TxtRegistro, "################")
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO VendaPedido(" + Chr(13)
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
        If MultReg <> TxtRegistro Then
            '********************************************************************************************************************
            '************************************* PRODUTO **********************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE VendaPedidoItemTmp SET "
            SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* PARCELA **********************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE VendaPedidoParcelaTmp SET "
            SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* FISCAIS **********************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE VendaPedidoFiscaisTmp SET "
            SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* COMISSAO *********************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE VendaPedidoComissaoTmp SET "
            SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '********************************************* SERVICO **************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE VendaPedidoServTmp SET "
            SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
        '************************************************************************************************************************
        '***************************************** PRODUTO **********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaPedidoItem "
        SQL = SQL + " SELECT * FROM VendaPedidoItemTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** PARCELA **********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaPedidoParcela "
        SQL = SQL + " SELECT * FROM VendaPedidoParcelaTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** FISCAIS **********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaPedidoFiscais "
        SQL = SQL + " SELECT * FROM VendaPedidoFiscaisTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** COMISSAO *********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaPedidoComissao "
        SQL = SQL + " SELECT * FROM VendaPedidoComissaoTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** SERVICO **********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaPedidoServ "
        SQL = SQL + " SELECT * FROM VendaPedidoServTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '***************************************** SUBITEM **************************************************************************
        '****************************************************************************************************************************
        If Opcao = "D" Then
            SQL = "INSERT INTO VendaPedidoSubItem "
            SQL = SQL + " SELECT " + MSqlStr(TxtRegistro) + ",Produto, SubItem, Quantidade, Unitario,Total FROM VendaPedidoSubItem WHERE Registro = " + MSqlStr(MultReg)
            AbreTabela.SqlSELECT (SQL)
        End If
         '************************************************************************************************************************
        If MultReg <> TxtRegistro And Opcao = "I" Then
            MsgBox "Registro Alterado ...", vbExclamation, "Atenção ! ! !"
        End If
        GoTo ExitSub
    End If
    If Not (Opcao = "I" Or Opcao = "D") Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE VendaPedido SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Registro = " + MSqlStr(Registro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** PRODUTO **********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaPedidoItem "
        SQL = SQL + " SELECT * FROM VendaPedidoItemTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** PARCELA **********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaPedidoParcela "
        SQL = SQL + " SELECT * FROM VendaPedidoParcelaTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** FISCAIS **********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaPedidoFiscais "
        SQL = SQL + " SELECT * FROM VendaPedidoFiscaisTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** COMISSAO *********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaPedidoComissao "
        SQL = SQL + " SELECT * FROM VendaPedidoComissaoTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** SERVICO **********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaPedidoServ "
        SQL = SQL + " SELECT * FROM VendaPedidoServTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
    End If
ExitSub:
    '****************************************************************************************************************************
    '********************************************* EXTENSO **********************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT Registro, Ordem, Valor FROM  VendaPedidoParcela WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            VrExtenso = CStr(TblCons("Valor"))
            Extenso
            SQL = "UPDATE VendaPedidoParcela SET "
            SQL = SQL + " Extenso1 = " + MSqlStr(ExtensoRetorno(1)) + ","
            SQL = SQL + " Extenso2 = " + MSqlStr(ExtensoRetorno(2)) + ","
            SQL = SQL + " Extenso3 = " + MSqlStr(ExtensoRetorno(3)) + " "
            SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
            SQL = SQL + " AND Ordem =" + MSqlStr(TblCons("Ordem"))
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
    '***************************************** SUBITEM **************************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE VendaPedidoSubItem " + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    SQL = SQL + " AND Produto NOT IN (SELECT Produto FROM VendaPedidoItem WHERE Registro = " + MSqlStr(TxtRegistro) + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    AjustarSubItem = False
    '****************************************************************************************************************************
    '************************** PEDIDO DE TRANSFERENCIA DUPLICADO - AJUSTANDO A GEMS ********************************************
    '****************************************************************************************************************************
    If Opcao = "D" Then
        If Right(TxtCfop, 3) = "152" Or Right(TxtCfop, 3) = "409" Then
           If InStr(TxtObservacao, "-GEMS:") <> 0 Then
                RegGems = Right(MRight(TxtObservacao, "-GEMS:"), 8)
                SQL = "UPDATE EstGems SET "
                SQL = SQL + " Observacao = " + MSqlStr("GERADO BASE SAIDAS COLETOR DE BARRAS-PEDIDO DUPLICADO:" + TxtRegistro)
                SQL = SQL + " WHERE Registro = " + MSqlStr(RegGems)
                AbreTabela.SqlSELECT (SQL)
           End If
        End If
    End If
    '****************************************************************************************************************************
    '**************************************** CONTROLE BIOMETRICO - OCOR_VENDAPEDIDO ********************************************
    '****************************************************************************************************************************
    Dim strBuffer As String
    Dim lngBufSize As Long
    Dim lngStatus As Long
    lngBufSize = 255
    strBuffer = String$(lngBufSize, " ")
    lngStatus = GetComputerName(strBuffer, lngBufSize)
    If lngStatus <> 0 Then
        SrtComputer = UCase(Left(strBuffer, lngBufSize))
    End If
    If Opcao = "I" Then
        If TxtFormaPgto = "48" Then
            SQL = "INSERT INTO Ocor_VendaPedido" + Chr(13)
            SQL = SQL + "(Data,Hora,Usuario,Maquina,Registro,Ocorrencia)" + Chr(13)
            SQL = SQL + " VALUES ("
            SQL = SQL + " " + MSqlDat(Date) + "," + Chr(13)
            SQL = SQL + " " + MSqlStr(Time) + "," + Chr(13)
            SQL = SQL + " " + MSqlStr(UsuarioOracle) + "," + Chr(13)
            SQL = SQL + " " + MSqlStr(SrtComputer) + "," + Chr(13)
            SQL = SQL + " " + MSqlStr(TxtRegistro) + "," + Chr(13)
            SQL = SQL + " " + MSqlStr("Cliente autorizado por controle Biométrico") + ")"
            AbreTabela.SqlSELECT (SQL)
        End If
    End If
End Sub
Private Sub Limpa_Campos()
    If TxtRegistro = "" Then Exit Sub
    '****************************************************************************************************************************
    GeradoDireto = False
    '****************************************************************************************************************************
    '***************************************** SUBITEM **************************************************************************
    '****************************************************************************************************************************
    If TxtRegistro <> "" And AjustarSubItem = True Then
        SQL = " DELETE VendaPedidoSubItem " + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
        SQL = SQL + " AND Produto NOT IN (SELECT Produto FROM VendaPedidoSubItem WHERE Registro = " + MSqlStr(TxtRegistro) + ")"
        AbreTabela.SqlSELECT (SQL)
    End If
    AjustarSubItem = False
    '****************************************************************************************************************************
    DescontoAjustado = False
    '****************************************************************************************************************************
    TxtRegistro = ""
    LblNavegacao = ""
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    LblBloqueio.Visible = False
    TxtDataPedido = ""
    TxtEmpresa = ""
    LblEmpresaDescricao.Caption = ""
    LblStatusDescricao.Caption = ""
    TxtEmitidoOk = ""
    TxtBoletoOk = ""
    TxtSerie = ""
    TxtNota = ""
    TxtContabilCalcular = ""
    TxtDestinatario = ""
    '****************************************************************************************************************************
    CepEntr = ""
    EnderecoEntr = ""
    BairroEntr = ""
    NumeroEntr = ""
    '****************************************************************************************************************************
    '********************************************* TOOLTIPMULTIPLAS LINHAS ******************************************************
    '****************************************************************************************************************************
    Dim ToolTipFont As New StdFont
    ToolTipFont.Name = "Courier New"
    ToolTipFont.Size = 8
    Set ToolTip = New cTooltip
    Dim Ms As String
    With ToolTip
        .Create Me.hwnd
        .MaxWidth = 400                                                                            'IN PIXELS
        .VisibleTime = 10000                                                                       'IN MILLISECONDS,2000 = 2 SECONDS
        .DelayTime = 500                                                                           'IN MILLISECONDS
        .AddControl TxtDestinatario, ""
    End With
    LblDestinatarioDescricao.Caption = ""
    TxtTransportador = ""
    LblTransportadorDescricao.Caption = ""
    TxtAssociado = ""
    LblAssociadoDescricao.Caption = ""
    TxtPlaca = ""
    TxtFrete = ""
    TxtCondicao = ""
    TxtComissao = ""
    TxtDocVinculo = ""
    TxtPrazo = ""
    TxtUsuarioCadastro = ""
    TxtDataMovimento = ""
    TxtEntSai = ""
    TxtIpi = ""
    TxtIcms = ""
    TxtOutrosDescontos = ""
    TxtSegFrete = ""
    TxtDesconto = ""
    TxtDespAces = ""
    TxtBaseIpi = ""
    TxtBaseIcms = ""
    TxtBaseIcmsSt = ""
    TxtIcmsSt = ""
    TxtBaseIcmsDevSt = ""
    TxtIcmsDevSt = ""
    TxtVrServicos = ""
    TxtVrIss = ""
    TxtValorContabil = ""
    TxtValorTotal = ""
    TxtValorGlobal = ""
    TxtTipoMovimento = ""
    TxtCfop = ""
    LblTipoMovimentoDescricao.Caption = ""
    '****************************************************************************************************************************
    '********************************************* PRODUTO 2 ********************************************************************
    '****************************************************************************************************************************
    '********************************************* GRID *************************************************************************
    '****************************************************************************************************************************
    On Error Resume Next
    For A = 0 To 20
        TxtGridProduto(A) = ""
    Next A
    ScrollProduto.Value = ScrollProduto.Min
    '****************************************************************************************************************************
    ChkUnitario.Value = 1
    '****************************************************************************************************************************
    TxtFreteItem = ""
    TxtDescontoItem = ""
    TxtPesoLiquido = ""
    TxtPesoBruto = ""
    TxtVolume = ""
    TxtNumero = ""
    '****************************************************************************************************************************
    '********************************************* GRID *************************************************************************
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridVendaPedidoItem.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridVendaPedidoItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridProduto.DataSource = TblGridVendaPedidoItem
    '****************************************************************************************************************************
    '********************************************* PARCELA 3 ********************************************************************
    '****************************************************************************************************************************
    TxtPrazoCalc = ""
    '********************************************* GRID *************************************************************************
    '****************************************************************************************************************************
    For A = 0 To 9
        TxtGridParcela(A) = ""
    Next A
    ScrollParcela.Value = ScrollParcela.Min
    '****************************************************************************************************************************
    TxtDataBaseFatura = ""
    TxtFormaPgto = ""
    TxtLocal = ""
    TxtParcelaCalcular = ""
    LblLocalDescricao = ""
    LblFormaPgtoDescricao = ""
    '****************************************************************************************************************************
    '********************************************* GRID *************************************************************************
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridVendaParcela.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridVendaParcela.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridParcela.DataSource = TblGridVendaParcela
    '****************************************************************************************************************************
    '********************************************* OBSERVACAO 4 *****************************************************************
    '****************************************************************************************************************************
    TxtObservacao = ""
    TxtDescricaoComplementar.Visible = False
    CmBuscarProduto.Visible = False
    TxtDescricaoComplementar = ""
    TxtDescricaoComplementarOk = ""
    TxtComplemento = ""
    TxtConferidoOk = ""
    TxtFaturaOk = ""
    TxtEstoqueOk = ""
    TxtReceberOk = ""
    TxtDuplicataOk = ""
    TxtCanceladoOk = ""
    TxtGemsOK = ""
    '****************************************************************************************************************************
    '********************************************* FISCAIS 5 ********************************************************************
    '****************************************************************************************************************************
    '********************************************* GRID *************************************************************************
    '****************************************************************************************************************************
    For A = 0 To 10
        TxtGridFiscais(A) = ""
    Next A
    ScrollFiscais.Value = ScrollFiscais.Min
    '****************************************************************************************************************************
    TxtFiscaisCalcular = ""
    TxtRegFiscal = ""
    '****************************************************************************************************************************
    '********************************************* GRID *************************************************************************
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridVendaPedidoFiscais.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridVendaPedidoFiscais.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridFiscais.DataSource = TblGridVendaPedidoFiscais
    '****************************************************************************************************************************
    '********************************************* COMISSAO *********************************************************************
    '****************************************************************************************************************************
    LblTotalVenda.Caption = ""
    LblTotalComissao.Caption = ""

    For A = 0 To 4
        TxtGridComissao(A) = ""
    Next A
    ScrollComissao.Value = ScrollComissao.Min
    '****************************************************************************************************************************
    TxtComissaoCalcular = ""
    '****************************************************************************************************************************
    '********************************************* GRID *************************************************************************
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridVendaPedidoComissao.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridVendaPedidoComissao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridComissao.DataSource = TblGridVendaPedidoComissao
    '****************************************************************************************************************************
    '********************************************* SERVICO  *********************************************************************
    '****************************************************************************************************************************
    For A = 0 To 12
        TxtGridServico(A) = ""
    Next A
    ScrollServico = 0
    '****************************************************************************************************************************
    '********************************************* GRID *************************************************************************
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridVendaPedidoServ.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridVendaPedidoServ.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridServico.DataSource = TblGridVendaPedidoServ
    '****************************************************************************************************************************
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If Opcao = "" Then Exit Sub
    If Opcao = "M" Then GoTo 1000
    BotaoGravar = True
    TabNavegacao.Tab = 0
    If TxtRegistro = "" Then TxtRegistro.SetFocus: GoTo ExitSub
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    If TxtDataPedido = "" Then TxtDataPedido.SetFocus: GoTo ExitSub
    If TxtEmpresa = "" Then TxtEmpresa.SetFocus: GoTo ExitSub
    'If TxtEmitidoOk = "" Then  TxtEmitidoOk.SetFocus: goto ExitSub
    'If TxtBoletoOk = "" Then  TxtBoletoOk.SetFocus: goto ExitSub
    If TxtSerie = "" Then TxtSerie = " "
    'If TxtNota = "" Then  TxtNota.SetFocus: goto ExitSub
    'If TxtContabilCalcular = "" Then  TxtContabilCalcular.SetFocus: goto ExitSub
    If TxtDestinatario = "" Then TxtDestinatario.SetFocus: GoTo ExitSub
    If TxtTransportador = "" Then TxtTransportador.SetFocus: GoTo ExitSub
    If TxtAssociado = "" Then TxtAssociado.SetFocus: GoTo ExitSub
    'If TxtPlaca = "" Then  TxtPlaca.SetFocus: goto ExitSub
    If TxtFrete = "" Then TxtFrete.SetFocus: GoTo ExitSub
    'If TxtCondicao = "" Then  TxtCondicao.SetFocus: goto ExitSub
    'If TxtComissao = "" Then  TxtComissao.SetFocus: goto ExitSub
    'If TxtDocVinculo = "" Then  TxtDocVinculo.SetFocus: goto ExitSub
    'If TxtPrazo = "" Then  TxtPrazo.SetFocus: goto ExitSub
    If TxtUsuarioCadastro = "" Then TxtUsuarioCadastro.SetFocus: GoTo ExitSub
    If TxtDataMovimento = "" Then TxtDataMovimento.SetFocus: GoTo ExitSub
    If TxtEntSai = "" Then TxtEntSai.SetFocus: GoTo ExitSub
    If TxtIpi = "" Then TxtIpi = "0"
    If TxtIcms = "" Then TxtIcms = "0"
    If TxtOutrosDescontos = "" Then TxtOutrosDescontos = "0"
    If TxtSegFrete = "" Then TxtSegFrete = "0"
    If TxtDesconto = "" Then TxtDesconto = "0"
    If TxtDespAces = "" Then TxtDespAces = "0"
    If TxtBaseIpi = "" Then TxtBaseIpi = "0"
    If TxtBaseIcms = "" Then TxtBaseIcms = "0"
    If TxtBaseIcmsSt = "" Then TxtBaseIcmsSt = "0"
    If TxtIcmsSt = "" Then TxtIcmsSt = "0"
    If TxtBaseIcmsDevSt = "" Then TxtBaseIcmsDevSt = "0"
    If TxtIcmsDevSt = "" Then TxtIcmsDevSt = "0"
    If TxtVrServicos = "" Then TxtVrServicos = "0"
    If TxtVrIss = "" Then TxtVrIss = "0"
    If TxtValorContabil = "" Then TxtValorContabil = "0"
    If TxtValorTotal = "" Then TxtValorTotal = "0"
    If TxtValorGlobal = "" Then TxtValorGlobal = "0"
    If TxtTipoMovimento = "" Then TxtTipoMovimento.SetFocus: GoTo ExitSub
    If TxtCfop = "" Then TxtCfop.SetFocus: GoTo ExitSub
    '****************************************************************************************************************************
    '********************************************* PRODUTO 2 ********************************************************************
    '****************************************************************************************************************************
    TabNavegacao.Tab = 1
    'If TxtFreteItem = "" Then  TxtFreteItem.SetFocus: goto ExitSub
    'If TxtDescontoItem = "" Then  TxtDescontoItem.SetFocus: goto ExitSub
    If TxtPesoLiquido = "" Then TxtPesoLiquido = "0"
    If TxtPesoBruto = "" Then TxtPesoBruto = "0"
    If TxtVolume = "" Then TxtVolume = "0"
    'If TxtNumero = "" Then  TxtNumero.SetFocus: goto ExitSub
    If TxtFormaPgto = "" Then TxtFormaPgto = "00"
    '****************************************************************************************************************************
    '********************************************* PARCELA 3 ********************************************************************
    '****************************************************************************************************************************
    TabNavegacao.Tab = 2
    If TxtEntSai = "S" Then
        If CmdParcela(0).Enabled = True Then
            If TxtLocal = "" Then TxtLocal = "00": DescricaoLocal: GoTo ExitSub
            If TxtFormaPgto = "" Then TxtFormaPgto = "00": DescricaoFormaPgto: GoTo ExitSub
            SQL = " SELECT Receber FROM CadTipoMovimento  WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            ReceberOk = TblCons("Receber")
            Set TblCons = Nothing
            If ReceberOk = "X" Then
                '****************************************************************************************************************************
                If TxtFormaPgto = "00" And Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then TabNavegacao.Tab = 2: TxtFormaPgto.SetFocus: GoTo ExitSub
                If TxtLocal = "00" Then TabNavegacao.Tab = 2: TxtLocal.SetFocus: GoTo ExitSub
                '****************************************************************************************************************************
                SQL = " SELECT  Sum(Valor) FROM VendaPedidoParcelaTmp"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (IsNull(TblCons(0))) Then
                    Saldo = TblCons(0)
                Else
                    Saldo = 0
                End If
                Set TblCons = Nothing
                If Saldo < MVal(TxtValorTotal) Then
                    TabNavegacao.Tab = 2
                    On Error Resume Next
                    CmdParcela(0).SetFocus
                    On Error GoTo 0
                    GoTo ExitSub
                End If
                If Saldo > MVal(TxtValorTotal) Then
                    MsgBox "Valor das parcelas não confere com  total", vbExclamation, "Atenção ! ! !"
                    Msg = MsgBox("Valor das parcelas estão maior que o total" + Chr(13) + Chr(13) + "Deseja jogar como despesa acessória  ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
                    If Msg = vbYes Then
                         TxtDespAces = MFormat(Saldo - MVal(TxtValorTotal), "99999999999#.##")
                    Else
                        TabNavegacao.Tab = 2
                        On Error Resume Next
                        CmdParcela(0).SetFocus
                        On Error GoTo 0
                        GoTo ExitSub
                    End If
                End If
            End If
        End If
    End If
    '****************************************************************************************************************************
    '********************************************* OBSERVACAO 4 *****************************************************************
    '****************************************************************************************************************************
    TabNavegacao.Tab = 3
    If TxtDescricaoComplementarOk <> "" Then
        If TxtDescricaoComplementar = "" Then TxtDescricaoComplementar.SetFocus: GoTo ExitSub
    End If
    'If TxtObservacao = "" Then TxtObservacao.SetFocus: GoTo ExitSub
    'If TxtDescricaoComplementarOk = "" Then TxtDescricaoComplementarOk.SetFocus: GoTo ExitSub
    'If TxtComplemento = "" Then TxtComplemento.SetFocus: GoTo ExitSub
    'If TxtConferidoOk = "" Then  TxtConferidoOk.SetFocus: goto ExitSub
    'If TxtFaturaOk = "" Then  TxtFaturaOk.SetFocus: goto ExitSub
    'If TxtEstoqueOk = "" Then  TxtEstoqueOk.SetFocus: goto ExitSub
    'If TxtReceberOk = "" Then  TxtReceberOk.SetFocus: goto ExitSub
    'If TxtDuplicataOk = "" Then  TxtDuplicataOk.SetFocus: goto ExitSub
    'If TxtCanceladoOk = "" Then  TxtCanceladoOk.SetFocus: goto ExitSub
    'If TxtGemsOk = "" Then  TxtGemsOk.SetFocus: goto ExitSub
    '****************************************************************************************************************************
    '********************************************* FISCAIS 5 ********************************************************************
    '****************************************************************************************************************************
    'If TxtFiscaisCalcular = "" Then  TxtFiscaisCalcular.SetFocus: goto ExitSub
    If TxtRegFiscal = "" Or MVal(TxtRegFiscal) <> 0 Then TxtRegFiscal = TxtEmpresa + Format(TxtDataPedido, "MMYY") + Right(TxtRegistro, 4)
    '****************************************************************************************************************************
    '********************************************* COMISSAO 6 *******************************************************************
    '****************************************************************************************************************************
    'If TxtComissaoCalcular = "" Then  TxtComissaoCalcular.SetFocus: goto ExitSub
    '****************************************************************************************************************************
    '********************************************* GRID *************************************************************************
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    DoEvents
    '****************************************************************************************************************************
1000
    If Opcao = "I" Or Opcao = "A" Or Opcao = "R" Then
        If TxtConferidoOk <> "X" Then
            Msg = MsgBox("DESEJA MARCAR COMO CONFERIDO ESTE PEDIDO ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
            If Msg = vbYes Then
                If TxtFormaPgto.Text = "48" Then
                    SQL = "SELECT * FROM CADDESTINATARIODADOS" + Chr(13)
                    SQL = SQL + "WHERE CODIGO = " + MSqlStr(TxtDestinatario)
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If Not TblCons.EOF Then
                        If TblCons("CTRLBIOMETRICO") = "X" Then
                            FrmBiometrico.Show
                        End If
                    End If
                Else
                    TxtConferidoOk = "X"
                End If
            End If
        End If
    End If
    If Opcao <> "C" Then
        Calcular
        Gravar.Enabled = True
        'Gravar.SetFocus
    End If
ExitSub:
    
    BotaoGravar = False
End Sub

Private Sub TabNavegacao_DblClick()
    Screen.MousePointer = 0
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    If TxtRegistro = "" Then
       TabNavegacao.Tab = 0
       Exit Sub
    End If
    
    If BotaoGravar = True Then Exit Sub
   
    If TabNavegacao.Tab = 1 Then
        For A = 0 To 20
            TxtGridProduto(A) = ""
        Next A
        If Opcao = "I" Or Opcao = "A" Then
            If (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And (Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949") Then
               TxtGridProduto(19).SetFocus
            Else
              TxtGridProduto(0).SetFocus
            End If
          Exit Sub
        Else
          On Error Resume Next
          CmdProduto(0).SetFocus
          Exit Sub
        End If
    End If
    If TabNavegacao.Tab = 2 Then
        If TxtGridParcela(0).Enabled = True Then
            ScrollParcela.Value = 60
            FraParcelaNavega.Left = 60
            FraParcelaDados.Left = 60
            If MVal(TxtValorTotal) <> 0 And FraParcela.Visible = True Then
               SQL = "SELECT COUNT(*) FROM  VendaPedidoParcelaTmp"
               Set TblConsQtd = AbreTabela.SqlSELECT(SQL)
               If TblConsQtd(0) = 0 Then
                    CalcularParcela
                    DisplayParcela
               End If
               Set TblConsQtd = Nothing
            End If
        End If
        If Opcao = "I" Or Opcao = "A" Then
           On Error Resume Next
           TxtGridParcela(0).SetFocus
           Exit Sub
        End If
    End If
    If TabNavegacao.Tab = 3 Then
       If Opcao = "I" Or Opcao = "A" Then
          MontaDecreto
          On Error Resume Next
          TxtObservacao.SetFocus
          Exit Sub
       End If
    End If
    If TabNavegacao.Tab = 4 Then
       ScrollFiscais.Value = 60
       FraFiscaisNavega.Left = 60
       FraFiscaisDados.Left = 60
       If Opcao = "I" Or Opcao = "A" Then
          On Error Resume Next
          TxtGridFiscais(0).SetFocus
          Exit Sub
       End If
    End If
    If TabNavegacao.Tab = 5 Then
       DisplayComissao
       If Opcao = "I" Or Opcao = "A" Then
          TxtGridComissao(0).SetFocus
       End If
    End If
    If TabNavegacao.Tab = 6 Then
       If Opcao = "I" Or Opcao = "A" Then
          TxtGridServico(0).SetFocus
       End If
    End If
    If TabNavegacao.Tab = 7 Then
       If Opcao = "I" Or Opcao = "A" Then
          TxtObservacaoFiscal.SetFocus
       End If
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
        TabNavegacao.Tab = 0: TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TabNavegacao.Tab = 0: TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TabNavegacao.Tab = 0: TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdReemitir" Then
        Opcao = "R"
        Desativa_Botao
        Gravar.Caption = "&Re Emitir a Nota Fiscal"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TabNavegacao.Tab = 0: TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TabNavegacao.Tab = 0: TxtRegistro.SetFocus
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
        OptDestinatario.Visible = True
        Navega.Visible = True
        CmdConferidoGeral.Visible = Fisco
        If CmdConferidoGeral.Visible = True Then
            OptRegistro.Value = True
            If CmdConferidoGeral.Visible = True Then CmdConferidoGeral.SetFocus
        ElseIf CmdConferidoGeral.Visible = True Then
            OptRegistro.SetFocus
        End If
    End If
    If Button.Key = "CmdListar" Then
        On Error Resume Next
        FrmRelVendaPedido.Show
        Unload Me
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridVendaPedidoSP.Show
    End If
    If Button.Key = "CmdDuplicar" Then
        Opcao = "D"
        Desativa_Botao
        Gravar.Caption = "&Duplicar Pedido"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TabNavegacao.Tab = 0: TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdEfetivar" Then
        Opcao = "M"
        Desativa_Botao
        Gravar.Caption = "&Alterar efetivação"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TabNavegacao.Tab = 0: TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
    If Button.Key = "CmdReSize" Then
        Me.Width = Me.Width * 1.1
        Me.Height = Me.Height * 1.1
        Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    End If
    OpcaoBase = Opcao
End Sub
Private Sub CmdConferidoGeral_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub CmdConferidoGeral_Click()
    Me.Hide
    Msg = MsgBox("Deseja realmente Calcular e Conferir PEDIDOS Automaticamente" + " ???", vbExclamation + vbYesNo, "Atenção !!!")
    If Msg = vbNo Then
        Me.Show: DoEvents
        Exit Sub
    End If
    Screen.MousePointer = 0
    Transfer = "": Me.Hide
    FrmSelDataPeriodo.Show 1
    CmdConferidoGeralOk
End Sub
Private Sub CmdConferidoGeralOk()
    If Transfer = "" Then
        Me.Show: DoEvents
        Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = Left(Transfer, 10): Mascara: DtIni = MascRetSql
    MascTip = "##/##/####": MascCpo = Right(Transfer, 10): Mascara: DtFin = MascRetSql
    '****************************************************************************************************************************
    Navega.Value = 0
    Navega.Min = 0
    '****************************************************************************************************************************
    SQL = "SELECT Count(*) FROM VendaPedido WHERE  DataPedido BETWEEN " + DtIni + " AND " + DtFin
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBasica)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        If TblCons(0) > 0 Then Navega.Max = TblCons(0)
        If TblCons(0) = 0 Then
            Screen.MousePointer = 0
            MsgBox "Não há registro nesta Data desta Empresa...", vbExclamation, "Atenção  ! ! !"
            Me.Show: DoEvents
            Limpa_Campos
            Ativa_Botao
            Screen.MousePointer = 0
            Exit Sub
        End If
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT T.Codigo AS Codigo,T.Nome AS Nome" + Chr(13)
    SQL = SQL + " FROM VendaPedido P,CadTipoMovimento T" + Chr(13)
    SQL = SQL + " WHERE P.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + " AND   P.DataPedido BETWEEN " + DtIni + " AND " + DtFin + Chr(13)
    SQL = SQL + " AND   P.Empresa = " + MSqlStr(EmpresaBasica) + Chr(13)
    SQL = SQL + " GROUP BY T.Codigo,T.Nome" + Chr(13)
    SQL = SQL + " ORDER BY T.Codigo,T.Nome"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    FrmSelLista.ListaSelecao.Clear
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            FrmSelLista.ListaSelecao.AddItem (TblCons("Codigo") + "-" + TblCons("Nome"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    FrmSelLista.Caption = "TIPOS DE MOVIMENTOS"
    FrmSelLista.Show 1
    '****************************************************************************************************************************
    Me.Show: DoEvents
    If Transfer = "" Then
        Me.Show: DoEvents
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM VendaPedido WHERE  DataPedido  BETWEEN " + DtIni + " AND " + DtFin
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBasica)
    SQL = SQL + " AND TipoMovimento " + Transfer
    SQL = SQL + " ORDER BY Registro"
    Set TblVendaPedido = AbreTabela.SqlSELECT(SQL)
    TblVendaPedido.MoveFirst
    Opcao = "A"
    While Not (TblVendaPedido.EOF)
        Ler_Tabela
        '****************************************************************************************************************************
        SQL = "SELECT Receber FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
        Set TblConsReceber = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblConsReceber("Receber")) Then
           FlagReceber = False
        Else
           FlagReceber = True
        End If
        Set TblConsReceber = Nothing
        '****************************************************************************************************************************
        Calcular
        If TxtRegFiscal = "" Or MVal(TxtRegFiscal) <> 0 Then TxtRegFiscal = TxtEmpresa + Format(TxtDataPedido, "MMYY") + Right(TxtRegistro, 4)
        '****************************************************************************************************************************
        If FlagReceber = True Then
           SQL = "SELECT COUNT(*) FROM VendaPedidoParcelaTmp"
           Set TblConsReceber = AbreTabela.SqlSELECT(SQL)
           If TblConsReceber(0) = 0 Then
              CalcularParcela
           End If
           Set TblConsReceber = Nothing
        End If
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        TxtConferidoOk = "X"
        If MVal(TxtNota) <> 0 Then TxtEmitidoOk = "X"
        Gravar_Tabela
        Navega.Value = Navega.Value + 1
        TblVendaPedido.MoveNext
    Wend
    Set TblVendaPedido = Nothing
    Opcao = "C"
    Unload Me
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbExclamation + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        If Registro <> TxtRegistro Then
            SQL = "SELECT Registro FROM VendaPedido WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblVendaPedido = AbreTabela.SqlSELECT(SQL)
            If Not (TblVendaPedido.EOF) Then
                MsgBox "Já Cadastrado", vbExclamation, "Atenção ! ! !"
                TabNavegacao.Tab = 0: TxtRegistro.SetFocus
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
    OptRegistro_Click
    Proximo.SetFocus
    Exit Sub
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtRegistro = "" Then Exit Sub
    For A = 0 To 20
        TxtGridProduto(A) = ""
    Next A
    For A = 0 To 9
        TxtGridParcela(A) = ""
    Next A
    For A = 0 To 11
        TxtGridFiscais(A) = ""
    Next A

    For A = 0 To 4
        TxtGridComissao(A) = ""
    Next A
    For A = 0 To 12
        TxtGridServico(A) = ""
    Next A
    Calcular
    DisplayComissao
    MontaDecreto
    Botao_Gravar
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
    If UCase(OrigemBusca) = UCase("FrmVendaPedidoDuplicata") Then
        Transfer = "FrmVendaPedidoDuplicata"
        Unload Me
        Exit Sub
    End If
    TabNavegacao.Tab = 0: TxtRegistro.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    On Error Resume Next
    TblVendaPedido.MoveFirst
    Ler_Tabela
    Navega.Value = 0
    Screen.MousePointer = 0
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
    If TblVendaPedido.BOF Then Exit Sub
    TblVendaPedido.MovePrevious
    If TblVendaPedido.BOF Then Exit Sub
    Ler_Tabela
    NavegaPosicao -1
    Screen.MousePointer = 0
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
    If TblVendaPedido.EOF Then Exit Sub
    TblVendaPedido.MoveNext
    If TblVendaPedido.EOF Then Exit Sub
    Ler_Tabela
    NavegaPosicao 1
    Screen.MousePointer = 0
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
    TblVendaPedido.MoveLast
    Ler_Tabela
    Navega.Value = Navega.Max
    Screen.MousePointer = 0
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
    On Error Resume Next
    TblVendaPedido.MoveFirst
    TblVendaPedido.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
    Screen.MousePointer = 0
End Sub
Private Sub OptRegistro_Click()
    On Error Resume Next
    Screen.MousePointer = vbHourglass
    Navega.Min = 0
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara: DtIni = MascRetSql
    MascTip = "##/##/####": MascCpo = Format(TblWorkEmp("Data"), "DD/MM/YYYY"): Mascara: DtFin = MascRetSql
    '****************************************************************************************************************************
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM VendaPedido WHERE  DataPedido  BETWEEN " + DtIni + " AND " + DtFin
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBasica)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        If TblCons(0) = 0 Then
            MsgBox "Não há registro sem pedidos para ser consultado...", vbExclamation, "Atenção ! ! !"
            Limpa_Campos
            Ativa_Botao
            Screen.MousePointer = 0
            Exit Sub
        End If
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM VendaPedido WHERE  DataPedido  BETWEEN " + DtIni + " AND " + DtFin
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBasica)
    Set TblVendaPedido = AbreTabela.SqlSELECT(SQL)
    TblVendaPedido.MoveFirst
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
Private Sub OptDestinatario_Click()
    On Error Resume Next
    Screen.MousePointer = vbHourglass
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM VendaPedido WHERE EmitidoOK IS NULL AND Empresa = " + MSqlStr(EmpresaBasica)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
        If TblCons(0) = 0 Then
            MsgBox "Não há registro sem pedidos para ser consultado...", vbExclamation, "Atenção ! ! !"
            Limpa_Campos
            Ativa_Botao
            Screen.MousePointer = 0
            Exit Sub
        End If
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM VendaPedido WHERE EmitidoOK IS NULL AND Empresa = " + MSqlStr(EmpresaBasica) + " ORDER BY Destinatario "
    Set TblVendaPedido = AbreTabela.SqlSELECT(SQL)
    TblVendaPedido.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptDestinatario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtRegistro_GotFocus()
    SQL = "SELECT Max(Registro) AS Registro FROM VendaPedido"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica)
    Set TblVendaPedido = AbreTabela.SqlSELECT(SQL)
    If TxtRegistro = "" Then
        If Opcao = "I" Then
            If IsNull(TblVendaPedido("Registro")) Then
                TxtRegistro = EmpresaBasica + "000000000001"
            Else
                TxtRegistro = CStr(Val(TblVendaPedido("Registro")) + 1)
            End If
        Else
            If IsNull(TblVendaPedido("Registro")) Then
                TxtRegistro = EmpresaBasica + "000000000000"
            Else
                TxtRegistro = CStr(Val(TblVendaPedido("Registro")))
            End If
        End If
    End If
    TxtRegistro = PFormat(TxtRegistro, "################")
    MensStatusBar "[F1]-Grid [F5]-Com Produto"
    TxtRegistro.SelStart = 0
    TxtRegistro.SelLength = Len(TxtRegistro)
    TxtRegistro.BackColor = &H80000016
End Sub
Private Sub TxtRegistro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF5 Or KeyCode = vbKeyF9 Then
        TxtRegistro = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistro
        If KeyCode = vbKeyF5 Then
            FrmGridVendaPedido.Show
        Else
            FrmGridVendaPedidoSP.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegistro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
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
    If Opcao = "I" Then TxtContabilCalcular = "X": TxtFiscaisCalcular = "X": TxtComissaoCalcular = "X"
    MascTip = "################": MascCpo = TxtRegistro: Mascara:
    If VerificacaoContabil = False Then
        TxtRegistro = EmpresaBasica + Mid(MascRet, 3)
    Else
        TxtRegistro = MascRet
    End If
    If TxtRegistro <> "" And TxtEmpresa = "" Then TxtEmpresa = EmpresaBasica: DescricaoEmpresa
    '****************************************************************************************************************************
    If Opcao = "I" Then ChkUnitario.Value = 1
    '****************************************************************************************************************************
    CriarTabelaTmp
    '****************************************************************************************************************************
    LblNavegacaoDescricao
    SQL = "SELECT Registro ,UsuarioCadastro,Nota, CanceladoOk FROM VendaPedido WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblVendaPedido = AbreTabela.SqlSELECT(SQL)
    If Not (TblVendaPedido.EOF) Then
        If Opcao <> "I" Then
            AlterarOk = True
            If TblVendaPedido("UsuarioCadastro") <> UsuarioOracle Then
                SQL = "SELECT Nome FROM MnuUsuario WHERE Usuario = " + MSqlStr(UsuarioOracle)
                Set TblUsu = AbreTabela.SqlSELECT(SQL)
                Nome = TblUsu("Nome")
                Set TblUsu = Nothing
                SQL = "SELECT * FROM MnuUsuario WHERE Usuario = " + MSqlStr(TblVendaPedido("UsuarioCadastro"))
                Set TblUsu = AbreTabela.SqlSELECT(SQL)
                Lider = "": If Not (IsNull(TblUsu("Lider"))) Then Lider = MNull(TblUsu("Lider"))
                Substituto = "":  If Not (IsNull(TblUsu("Substituto"))) Then Substituto = MNull(TblUsu("Substituto"))
                Suplente = "":  If Not (IsNull(TblUsu("Suplente"))) Then Suplente = MNull(TblUsu("Suplente"))
                Set TblUsu = Nothing
                AlterarOk = False
                If (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And EmpresaFixa <> "00" And TxtEstoqueOk = "" And TxtPagarOk = "" Then AlterarOk = True: GoTo 1000
                If InStr(Nome, "(DBA)") <> 0 Then AlterarOk = True: GoTo 1000
                If InStr(Nome, "(ADM)") <> 0 Then AlterarOk = True: GoTo 1000
                If InStr(Nome, "(FISCO)") <> 0 Then AlterarOk = True: GoTo 1000
                If UsuarioOracle = Lider Then AlterarOk = True: GoTo 1000
                If UsuarioOracle = Substituto Then AlterarOk = True: GoTo 1000
                If UsuarioOracle = Suplente Then AlterarOk = True: GoTo 1000
            End If
1000
            If AlterarOk = False Then
                Ms = "Este Pedido é de responsabilidade do usuário " + TblVendaPedido("UsuarioCadastro") + Chr(13) + Chr(13)
                Ms = Ms + "Somente " + TblVendaPedido("UsuarioCadastro")
                If Lider <> "" Then Ms = Ms + " ou " + Lider
                If Substituto <> "" Then Ms = Ms + " ou " + Substituto + " "
                If Suplente <> "" Then Ms = Ms + " ou " + Suplente + " "
                Ms = Ms + " poderá abri-la ..."
                MsgBox Ms, vbExclamation, "Atenção !!!"
                TabNavegacao.Tab = 0: TxtRegistro.SetFocus
                Exit Sub
            End If
        End If
        If Opcao = "E" Then
            If TblVendaPedido("Nota") <> "" Then
                Ler_Tabela
                MsgBox "NOTA FISCAL EMITIDA NÃO PODE SER EXCLUIDO ...", vbExclamation, "Atenção ! ! !"
                TxtRegistro.SetFocus
                Exit Sub
            End If
        End If
        If Opcao <> "M" Then
            If TblVendaPedido("CanceladoOk") = "X" Then
                Ler_Tabela
                MsgBox "Registro Cancelado", vbExclamation, "Atenção ! ! !"
            End If
        End If
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbExclamation, "Atenção ! ! !"
            Limpa_Campos
            TabNavegacao.Tab = 0: TxtRegistro.SetFocus
            Exit Sub
        End If
        If Opcao = "V" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        If Opcao = "D" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        If Opcao = "M" Then
            TabNavegacao.Tab = 3
            TxtConferidoOk.SetFocus
        End If
        If Opcao = "A" Or Opcao = "M" Or Opcao = "R" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "M" Or Opcao = "R" Or Opcao = "D" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TabNavegacao.Tab = 0: TxtRegistro.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtEmpresa_GotFocus()
    If TxtRegistro <> "" And TxtEmpresa = "" Then TxtEmpresa = EmpresaBasica
    MensStatusBar "[F1]-Grid"
    TxtEmpresa.SelStart = 0
    TxtEmpresa.SelLength = Len(TxtEmpresa)
    TxtEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtEmpresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEmpresa = ""
        FocoPoint = True
        Set Foco = Me.TxtEmpresa
        FrmGridCadEmpresa.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmpresa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmpresa_LostFocus()
    TxtEmpresa.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtEmpresa) <> 0 Then
        MascTip = "##": MascCpo = TxtEmpresa: Mascara: TxtEmpresa = MascRet
        DescricaoEmpresa
    End If
End Sub
Private Sub DescricaoEmpresa()
    On Error Resume Next
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
        Set TblConsCep = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsCep.EOF) Then
            LblEmpresaDescricao.Caption = TblCons("Fantasia") + "-" + TblConsCep("UF")
        End If
        '****************************************************************************************************************************
        SQL = "SELECT Codigo FROM CadMunicipio" + Chr(13)
        SQL = SQL + " WHERE Uf = " + MSqlStr(TblConsCep("UF")) + Chr(13)
        SQL = SQL + " AND   Nome = " + MSqlStr(TblConsCep("Nome"))
        Set TblConsMun = AbreTabela.SqlSELECT(SQL)
        If TblConsMun.EOF Then
            MsgBox "Código do Município Não Cadastrado para " + TblConsCep("Nome") + "/" + TblConsCep("UF"), vbCritical, "Atenção ! ! !"
        End If
        Set TblConsMun = Nothing
        '****************************************************************************************************************************
        Set TblConsCep = Nothing
    Else
        LblEmpresaDescricao.Caption = ""
        If TxtEmpresa <> "" Then
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
    If Right(LblDestinatarioDescricao, 2) <> Right(LblEmpresaDescricao, 2) Then
        ForaEstado = True
    End If
    If TxtEntSai = "E" Then
       If ForaEstado = False Then
           TxtCfop = "1" + Mid(TxtCfop, 2)
       Else
           TxtCfop = "2" + Mid(TxtCfop, 2)
       End If
       If Right(Trim(LblDestinatarioDescricao), 1) = "-" Then TxtCfop = "1" + Mid(TxtCfop, 2)
       If Right(LblDestinatarioDescricao, 2) = "IM" Then
           TxtCfop = "3" + Mid(TxtCfop, 2)
       End If
    Else
       If ForaEstado = False Then
           TxtCfop = "5" + Mid(TxtCfop, 2)
       Else
           TxtCfop = "6" + Mid(TxtCfop, 2)
       End If
       If Right(Trim(LblDestinatarioDescricao), 1) = "-" Then TxtCfop = "5" + Mid(TxtCfop, 2)
       If Right(LblDestinatarioDescricao, 2) = "EX" Then
           TxtCfop = "7" + Mid(TxtCfop, 2)
       End If
       
    End If
    If Len(TxtCfop) <> 4 Then TxtCfop = ""
End Sub
Private Sub TxtDestinatario_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDestinatario.SelStart = 0
    TxtDestinatario.SelLength = Len(TxtDestinatario)
    TxtDestinatario.BackColor = &H80000005
End Sub
Private Sub TxtDestinatario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDestinatario = ""
        FocoPoint = True
        Set Foco = Me.TxtDestinatario
        If UCase(TabelaDestinatario) = UCase("CadCliente") Then
            FrmGridCadCliente.Show
        Else
            FrmGridCadDestinatario.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDestinatario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        MascTip = "#####-#": MascCpo = TxtDestinatario: Mascara: TxtDestinatario = MascRet
        DescricaoDestinatario
        Calcular
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDestinatario_LostFocus()
    TxtDestinatario.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtDestinatario) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtDestinatario: Mascara: TxtDestinatario = MascRet
        DescricaoDestinatario
        Screen.MousePointer = 0
    End If
End Sub
Private Sub DescricaoDestinatario()
     OrgaoPublico = False: ChkOrgaoPublico.Value = 0
     MicroEmpresa = False: ChkMicroEmpresa.Value = 0
     FisJur = False: ChkFisJur.Value = 0
     ForaEstado = False
     SQL = "SELECT * FROM " + TabelaDestinatario + "  WHERE Codigo = " + MSqlStr(TxtDestinatario)
     Set TblConsDest = AbreTabela.SqlSELECT(SQL)
     If Not (TblConsDest.EOF) Then
         LocalCobr = TblConsDest("Local")
         If Opcao = "I" Or Opcao = "A" Then
             If IsNull(TblConsDest("Ativo")) Then
                 MsgBox UCase("Destinatário" + Chr(13) + Chr(13) + "  Desativado"), vbSystemModal, "Atenção !!! "
                 TxtDestinatario.SetFocus
                 Set TblConsDest = Nothing
                 Exit Sub
             End If
         End If
         If TxtCondicao = "" Then TxtCondicao = TblConsDest("Condicao1"): DescricaoStatus
         If TxtFormaPgto = "" Then TxtFormaPgto = PFormat(TblConsDest("FormaPgto"), "##"): DescricaoFormaPgto
         If Not (IsNull(TblConsDest("Observacao"))) Then
             TxtDestinatario.FontBold = True
             TxtDestinatario.ForeColor = &HC0&
             LblDestinatarioDescricao.FontBold = True
             LblDestinatarioDescricao.ForeColor = &HC0&
             Ms = "": MsCol = "": Col = 0
             For A = 1 To Len(TblConsDest("Observacao"))
                 MsCol = MsCol + Mid(TblConsDest("Observacao"), A, 1)
                 Col = Col + 1
                 If Col > 30 And Mid(TblConsDest("Observacao"), A, 1) = " " Then
                     Ms = Ms + Trim(MsCol) + Chr(13): MsCol = "": Col = 0
                 End If
                 If Mid(TblConsDest("Observacao"), A, 1) = ":" Or Mid(TblConsDest("Observacao"), A, 1) = "," Then
                     Ms = Ms + Trim(MsCol) + Chr(13): MsCol = "": Col = 0
                 End If
             Next A
             Ms = Ms + Trim(MsCol)
             ToolTip.AddControl TxtDestinatario, Ms
         Else
             TxtDestinatario.FontBold = False
             TxtDestinatario.ForeColor = &H80000012
             LblDestinatarioDescricao.FontBold = False
             LblDestinatarioDescricao.ForeColor = &H80000012
         End If
         If TblConsDest("Tipo") = "99" Then OrgaoPublico = True: ChkOrgaoPublico.Value = 1
         If TblConsDest("Tipo") = "98" Then MicroEmpresa = True: ChkMicroEmpresa.Value = 1
         If TblConsDest("FisJur") = "F" Then FisJur = True: ChkFisJur.Value = 1
         CepPadrao = TblConsDest("Cep"): VerCepPadrao
         SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblConsDest("Cep"))
         Set TblConsCep = AbreTabela.SqlSELECT(SQL)
         If Not (TblConsCep.EOF) Then
             TipoDestinatario = TblConsDest("Tipo")
             LblDestinatarioDescricao.Caption = TblConsDest("Nome") + " " + TblConsDest("CnpjCpf") + " P:" + TblConsDest("FisJur") + " T:" + TipoDestinatario + " " + TblConsCep("UF")
            '****************************************************************************************************************************
            If CepEntr = "" Then CepEntr = MNull(TblConsDest("CepEntr"))
            If EnderecoEntr = "" Then EnderecoEntr = MNull(TblConsDest("EnderecoEntr"))
            If BairroEntr = "" Then BairroEntr = MNull(MNull(TblConsDest("BairroEntr")))
            If NumeroEntr = "" Then NumeroEntr = MNull(MNull(TblConsDest("NumeroEntr")))
            TxtDestinatario.ToolTipText = "ENTREGA:" + CepEntr + " " + EnderecoEntr + " " + NumeroEntr + " " + BairroEntr
            '****************************************************************************************************************************
            SQL = "SELECT Codigo FROM CadMunicipio" + Chr(13)
            SQL = SQL + " WHERE Uf = " + MSqlStr(TblConsCep("UF")) + Chr(13)
            SQL = SQL + " AND   Nome = " + MSqlStr(Trim(TblConsCep("Nome")))
            Set TblConsMun = AbreTabela.SqlSELECT(SQL)
            If TblConsMun.EOF Then
                MsgBox "Código do Município Não Cadastrado para " + TblConsCep("Nome") + "/" + TblConsCep("UF"), vbCritical, "Atenção ! ! !"
            End If
            Set TblConsMun = Nothing
            '****************************************************************************************************************************
             If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
                 Condicao1 = TblConsDest("Condicao1")
                 Condicao2 = TblConsDest("Condicao2")
                 If TipoOracle <> "COMERCIO" Then
                     If TxtAssociado = "" Then TxtAssociado = TblConsDest("Associado"): DescricaoAssociado
                 End If
                 If TxtLocal = "" Then TxtLocal = LocalCobr
                 DescricaoLocal
                 Set TblConsDest = Nothing
                 CalcularStatus
             Else
                 If TxtPrazo = "" Then TxtPrazo = "0"
                 If TxtLocal = "" Then TxtLocal = LocalCobr
                 DescricaoLocal
             End If
             If TxtFormaPgto = "" Then TxtFormaPgto = "00": DescricaoFormaPgto
         End If
         Set TblConsCep = Nothing
     Else
         ToolTip.AddControl TxtDestinatario, ""
         LblDestinatarioDescricao.Caption = ""
         If TxtDestinatario <> "" Then
             MsgBox "Destinatario Não Cadastrado", vbExclamation, "Atenção ! ! !"
             TxtDestinatario.SetFocus
             TxtDestinatario.SelStart = 0
             TxtDestinatario.SelLength = Len(TxtDestinatario)
             TxtDestinatario.BackColor = &H80000005
             Exit Sub
         End If
     End If
     Set TblConsDest = Nothing
     If Right(LblDestinatarioDescricao, 2) <> Right(LblEmpresaDescricao, 2) Then
        ForaEstado = True
     End If
    If TxtEntSai = "E" Then
       If ForaEstado = False Then
           TxtCfop = "1" + Mid(TxtCfop, 2)
       Else
           TxtCfop = "2" + Mid(TxtCfop, 2)
       End If
       If Right(Trim(LblDestinatarioDescricao), 1) = "-" Then TxtCfop = "1" + Mid(TxtCfop, 2)
       If Right(LblDestinatarioDescricao, 2) = "IM" Then
           TxtCfop = "3" + Mid(TxtCfop, 2)
       End If
    Else
       If ForaEstado = False Then
           TxtCfop = "5" + Mid(TxtCfop, 2)
       Else
           TxtCfop = "6" + Mid(TxtCfop, 2)
       End If
       If Right(Trim(LblDestinatarioDescricao), 1) = "-" Then TxtCfop = "5" + Mid(TxtCfop, 2)
       If Right(LblDestinatarioDescricao, 2) = "EX" Then
           TxtCfop = "7" + Mid(TxtCfop, 2)
       End If
    End If
    If Len(TxtCfop) <> 4 Then TxtCfop = ""
End Sub
Private Sub CalcularStatus()
    If IntegracaoTerceiros = True Then Exit Sub
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then Exit Sub
    '****************************************************************************************************************************
    If TxtConferidoOk = "T" Then Exit Sub
    If MVal(TxtCondicao) = 0 Then TxtCondicao = "01"
50
    SQL = "SELECT * FROM VendaStatus WHERE Codigo = " + MSqlStr(TxtCondicao)
    Set TblStatus = AbreTabela.SqlSELECT(SQL)
    If TblStatus.EOF Then
       TxtCondicao = "01"
       Set TblStatus = Nothing
       GoTo 50
    End If
    If Not (TblStatus.EOF) Then
        If TxtConferidoOk = "X" Then Exit Sub
        If Not (MVal(TxtPrazo) <= 0 Or Opcao = "I") Then Exit Sub
        If TxtDataPedido = "" Then TxtDataPedido = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
        VencimentoBase = Format(CDate(TxtDataPedido) + Val(TblStatus("PrazoDias")), "DD/MM/YYYY")
        VencimentoReal = Format(CDate(TxtDataPedido) + Val(TblStatus("PrazoDias")), "DD/MM/YYYY")
        If TblStatus("FixoMes") = "X" Then
            DiaVen = Left(VencimentoReal, 2)
            MesVen = Mid(VencimentoReal, 4, 2)
            AnoVen = Right(VencimentoReal, 4)
            Barra = 0
100
            Barra = InStr(Barra + 1, TblStatus("Faixa"), "/")
            If Barra = 0 Then GoTo 300
            DiaMin = Mid(TblStatus("Faixa"), Barra - 2, 2)
            DiaMax = Mid(TblStatus("Faixa"), Barra + 1, 2)
            MesPrx = Mid(TblStatus("Faixa"), Barra + 3, 1)
            DttVen = Mid(TblStatus("Faixa"), Barra + 4, 2)
            If DiaVen >= DiaMin And DiaVen <= DiaMax Then GoTo 200
            GoTo 100
200
            DiaVen = DttVen
            If MesPrx = "P" Then
                MesVen = MesVen + 1
                If MesVen = 13 Then
                    MesVen = 1
                    AnoVen = AnoVen + 1
                End If
            End If
            MascTip = "##": MascCpo = DiaVen: Mascara: DiaVen = MascRet
            MascTip = "##": MascCpo = MesVen: Mascara: MesVen = MascRet
            MascTip = "####": MascCpo = AnoVen: Mascara: AnoVen = MascRet
            VencimentoReal = DiaVen + "/" + MesVen + "/" + AnoVen
            If VencimentoReal <= VencimentoBase Then
                MesVen = MesVen + 1
                If MesVen = 13 Then
                    MesVen = 1
                    AnoVen = AnoVen + 1
                End If
                MascTip = "##": MascCpo = DiaVen: Mascara: DiaVen = MascRet
                MascTip = "##": MascCpo = MesVen: Mascara: MesVen = MascRet
                MascTip = "####": MascCpo = AnoVen: Mascara: AnoVen = MascRet
                VencimentoReal = DiaVen + "/" + MesVen + "/" + AnoVen
            End If
        End If
300
        If Not (IsNull(TblStatus("FixoSemana"))) Then
            For A = 0 To 6
                Sem = UCase(Left(Format(CDate(VencimentoReal) + A, "Long Date"), 3))
                If Sem = "SUN" Or Sem = "DOM" Then DiaSem = "1"
                If Sem = "MON" Or Sem = "SEG" Then DiaSem = "2"
                If Sem = "TUE" Or Sem = "TER" Then DiaSem = "3"
                If Sem = "WED" Or Sem = "QUA" Then DiaSem = "4"
                If Sem = "THU" Or Sem = "QUI" Then DiaSem = "5"
                If Sem = "FRY" Or Sem = "SEX" Then DiaSem = "6"
                If Sem = "SAT" Or Sem = "SÁB" Then DiaSem = "7"
                If DiaSem = TblStatus("FixoSemana") Then
                    VencimentoReal = Format(CDate(VencimentoReal) + A, "DD/MM/YYYY")
                    Exit For
                End If
            Next A
        End If
        If Mid(VencimentoReal, 4, 2) = "02" And Left(VencimentoReal, 2) > "28" Then
            VencimentoReal = "28/02/" + Right(VencimentoReal, 4)
        End If
        DataBase = CDate(VencimentoReal) - 1
        FeriadoOk = False
500
        DataBase = CDate(DataBase) + 1
        Sem = UCase(Left(Format(DataBase, "Long Date"), 3))
        If Not (Sem = "SÁB" Or Sem = "DOM" Or Sem = "SAT" Or Sem = "SUN") Then
            MascTip = "##/##/####": MascCpo = DataBase: Mascara
            SQL = "SELECT * FROM CadFeriado WHERE Data = " + MascRetSql
            AbreTabela.SqlSELECT (SQL)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                VencimentoReal = Format(CDate(DataBase), "DD/MM/YYYY")
                If FeriadoOk = False Then
                    GoTo 1000
                Else
                    GoTo 300
                End If
            Else
                FeriadoOk = True
            End If
        End If
        GoTo 500
1000
        TxtPrazo = CDate(VencimentoReal) - CDate(TxtDataPedido)
        If TxtComissao = "" Then TxtComissao = TblStatus("Comissao")
        Set TblStatus = Nothing
    End If
End Sub
Private Sub TxtTransportador_GotFocus()
    MensStatusBar "[F1]-Transp   [F9]-Fornec"
    TxtTransportador.SelStart = 0
    TxtTransportador.SelLength = Len(TxtTransportador)
    TxtTransportador.BackColor = &H80000016
End Sub
Private Sub TxtTransportador_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTransportador = ""
        FocoPoint = True
        Set Foco = Me.TxtTransportador
        If KeyCode = vbKeyF1 Then FrmGridVendaTransportador.Show
        If KeyCode = vbKeyF9 Then FrmGridCadFornecedor.Show
        If Len(Trim(TxtTransportador)) = 7 Then
            TxtTransportador = TxtTransportador + "/000"
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTransportador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTransportador_LostFocus()
    TxtTransportador.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTransportador) <> 0 Then
        If Len(Trim(TxtTransportador)) <= 7 Then
            TxtTransportador = TxtTransportador + "/000"
        End If
        MascTip = "#####-#/###": MascCpo = TxtTransportador: Mascara: TxtTransportador = MascRet
        DescricaoTransportador
    End If
End Sub
Private Sub DescricaoTransportador()
    On Error Resume Next
    If Len(Trim(TxtTransportador)) = 7 Then
        TxtTransportador = TxtTransportador + "/000"
    End If
    If TxtTransportador = "00000-0/000" Then LblTransportadorDescricao.Caption = "O MESMO": Exit Sub
    SQL = "SELECT * FROM CadFornecedor WHERE Codigo = " + MSqlStr(Left(TxtTransportador, 7))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTransportadorDescricao.Caption = TblCons("Nome")
    Else
        LblTransportadorDescricao.Caption = ""
        If TxtTransportador <> "" Then
            MsgBox "Fornecedor/Transportador Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtTransportador.SetFocus
        End If
    End If
    Set TblCons = Nothing
    If Right(TxtTransportador, 3) <> "000" Then
        SQL = "SELECT * FROM VendaTransportador WHERE Codigo = " + MSqlStr(Left(TxtTransportador, 7)) + " AND Transportador = " + MSqlStr(Right(TxtTransportador, 3))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            LblTransportadorDescricao.Caption = LblTransportadorDescricao.Caption + "/" + TblCons("Motorista")
            If TxtPlaca = "" Or Opcao = "I" Then TxtPlaca = TblCons("Placa")
        Else
            LblTransportadorDescricao.Caption = ""
            If TxtTransportador <> "" Then
                MsgBox "Transportador do Fornecedor Não Cadastrado", vbExclamation, "Atenção ! ! !"
                TxtTransportador.SetFocus
            End If
        End If
    Else
        SQL = "SELECT * FROM VendaTransportador WHERE Chave = " + AspTip + TxtTransportador + AspTip
        Set TblConsTransp = AbreTabela.SqlSELECT(SQL)
        If TblConsTransp.EOF Then
            SQL = "INSERT INTO VendaTransportador (" + Chr(13)
            SQL = SQL + "Codigo" + ", " + Chr(13)
            SQL = SQL + "Transportador" + ", " + Chr(13)
            SQL = SQL + "Motorista" + ", " + Chr(13)
            SQL = SQL + "Placa" + ", " + Chr(13)
            SQL = SQL + "Chave " + ") " + Chr(13)
            SQL = SQL + "VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(Left(TxtTransportador, 7)) + ", " + Chr(13)
            SQL = SQL + AspTip + "000" + AspTip + ", " + Chr(13)
            SQL = SQL + AspTip + "O PROPRIO" + AspTip + ", " + Chr(13)
            SQL = SQL + AspTip + "        " + AspTip + ", " + Chr(13)
            SQL = SQL + AspTip + TxtTransportador + AspTip + ") " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
        Set TblConsTransp = Nothing
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtPlaca_GotFocus()
    If TxtPlaca = "AAA-0000" Or TxtPlaca = "AAA 0000" Then TxtPlaca = ""
    TxtPlaca.SelStart = 0
    TxtPlaca.SelLength = Len(TxtPlaca)
    TxtPlaca.BackColor = &H80000016
End Sub
Private Sub TxtPlaca_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPlaca_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtPlaca_LostFocus()
    TxtPlaca.BackColor = &H80000005
    If TxtPlaca <> "" Then
        If Not (Mid(TxtPlaca, 4, 1) = " " Or Mid(TxtPlaca, 4, 1) = "-") Then
            MsgBox "Use o seguinte formato para a Placa ABC 1234", vbExclamation, "Atenção ! ! !"
            TxtPlaca.SetFocus
            Exit Sub
        End If
        For A = 1 To 3
            If Mid(TxtPlaca, A, 1) < "A" Or Mid(TxtPlaca, A, 1) > "Z" Then
                MsgBox "Use o seguinte formato para a Placa ABC 1234", vbExclamation, "Atenção ! ! !"
                TxtPlaca.SetFocus
                Exit Sub
            End If
        Next A
        For A = 5 To 8
            If Mid(TxtPlaca, A, 1) < "0" Or Mid(TxtPlaca, A, 1) > "9" Then
                MsgBox "Use o seguinte formato para a Placa ABC 1234", vbExclamation, "Atenção ! ! !"
                TxtPlaca.SetFocus
                Exit Sub
            End If
        Next A
    End If
End Sub
Private Sub TxtFrete_GotFocus()
    TxtFrete.SelStart = 0
    TxtFrete.SelLength = Len(TxtFrete)
    TxtFrete.BackColor = &H80000016
End Sub
Private Sub TxtFrete_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then TxtTipoMovimento.SetFocus
End Sub
Private Sub TxtFrete_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TxtTipoMovimento.SetFocus: Exit Sub
End Sub
Private Sub TxtFrete_LostFocus()
    TxtFrete.BackColor = &H80000005
End Sub
Private Sub TxtAssociado_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtAssociado.SelStart = 0
    TxtAssociado.SelLength = Len(TxtAssociado)
    TxtAssociado.BackColor = &H80000016
End Sub
Private Sub TxtAssociado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtAssociado = ""
        FocoPoint = True
        Set Foco = Me.TxtAssociado
        Transfer = "": FrmGridCadAssociado.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAssociado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        MascTip = "####": MascCpo = TxtAssociado: Mascara: TxtAssociado = MascRet
        DisplayComissao
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAssociado_LostFocus()
    TxtAssociado.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtAssociado) <> 0 Then
        MascTip = "####": MascCpo = TxtAssociado: Mascara: TxtAssociado = MascRet
        DescricaoAssociado
    End If
End Sub
Private Sub DescricaoAssociado()
    On Error Resume Next
    SQL = "SELECT * FROM CadAssociado WHERE Codigo = " + MSqlStr(TxtAssociado)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblAssociadoDescricao.Caption = TblCons("Nome")
    Else
        LblAssociadoDescricao.Caption = ""
        If TxtAssociado <> "" Then
            MsgBox "Associado Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtAssociado.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCondicao_GotFocus()
    MensStatusBar "[F1]-Grid"
    Screen.MousePointer = 0
    TxtCondicao.SelStart = 0
    TxtCondicao.SelLength = Len(TxtCondicao)
    TxtCondicao.BackColor = &H80000016
End Sub
Private Sub TxtCondicao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDestinatario = ""
        FocoPoint = True
        Set Foco = Me.TxtCondicao
        FrmGridVendaStatus.Show
    End If
End Sub
Private Sub TxtCondicao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCondicao_LostFocus()
    MensStatusBar ""
    TxtCondicao.BackColor = &H80000005
    If Len(TxtCondicao) <> 0 Then
        MascTip = "##": MascCpo = TxtCondicao: Mascara: TxtCondicao = MascRet
        CalcularStatus
        DescricaoStatus
    Else
        LblStatusDescricao.Caption = ""
    End If
End Sub
Private Sub DescricaoStatus()
    If TxtCondicao = "" Then Exit Sub
    If TxtCondicao = "00" Then Exit Sub
    SQL = "SELECT * FROM VendaStatus WHERE Codigo = " + MSqlStr(TxtCondicao)
    Set TblConsStatus = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsStatus.EOF) Then
        AcrescimoBase = 1
        DescontoBase = 1
        LblStatusDescricao.Caption = CStr(MNull(TblConsStatus("PrazoDias"))) + "dd " + MFormat(TblConsStatus("Acrescimo"), "99#,##%")
    Else
        LblStatusDescricao.Caption = ""
        If TxtCondicao <> "" Then
            MsgBox "Status Não Cadastrado", vbExclamation, "Atenção !!!"
            TabNavegacao.Tab = 0
            TxtCondicao.SetFocus
        End If
    End If
    Set TblConsStatus = Nothing
End Sub
Private Sub TxtComissao_Change()
    LblComissaoPadrao = TxtComissao
End Sub
Private Sub TxtComissao_GotFocus()
    TxtComissao.SelStart = 0
    TxtComissao.SelLength = Len(TxtComissao)
    TxtComissao.BackColor = &H80000016
End Sub
Private Sub TxtComissao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtComissao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        DisplayComissao
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtComissao_LostFocus()
    TxtComissao.BackColor = &H80000005
    If Len(TxtComissao) <> 0 Then
        MascTip = "99#,###": MascCpo = TxtComissao: Mascara: TxtComissao = MascRet
    End If
End Sub
Private Sub TxtPrazo_GotFocus()
    TxtPrazo.SelStart = 0
    TxtPrazo.SelLength = Len(TxtPrazo)
    TxtPrazo.BackColor = &H80000016
End Sub
Private Sub TxtPrazo_Change()
    TxtPrazoCalc = TxtPrazo
End Sub
Private Sub TxtPrazo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPrazo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtPrazo <> "" Then
            Sendkeys "{TAB}"
        Else
            TxtDestinatario.SetFocus
        End If
        If MVal(TxtValorTotal) = 0 Then
            Sendkeys "{TAB}"
            Exit Sub
        End If
        Msg = MsgBox("Recalcular parcelas iguais de acordo com o Prazo específico ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
        If Msg = vbYes Then CalcularParcela
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPrazo_LostFocus()
    TxtPrazo.BackColor = &H80000005
End Sub
Private Sub TxtDocVinculo_GotFocus()
    TxtDocVinculo.SelStart = 0
    TxtDocVinculo.SelLength = Len(TxtDocVinculo)
    TxtDocVinculo.BackColor = &H80000016
End Sub
Private Sub TxtDocVinculo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDocVinculo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtDocVinculo_LostFocus()
    TxtDocVinculo.BackColor = &H80000005
 End Sub
Private Sub TxtDataPedido_GotFocus()
    If Opcao = "I" And (TxtDataPedido = "" Or MVal(TxtDataPedido) = 0) Then
        TxtDataPedido = CStr(TblWorkEmp("Data"))
    End If
    TxtDataPedido.SelStart = 0
    TxtDataPedido.SelLength = Len(TxtDataPedido)
    TxtDataPedido.BackColor = &H80000016
End Sub
Private Sub TxtDataPedido_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataPedido_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataPedido_LostFocus()
    TxtDataPedido.BackColor = &H80000005
    If Len(TxtDataPedido) <> 0 Then
        Set Foco = Me.TxtDataPedido
        MascTip = "##/##/####": MascCpo = TxtDataPedido: Mascara: TxtDataPedido = MascRet
        LblNavegacaoDescricao
    End If
End Sub
Private Sub TxtDataMovimento_GotFocus()
    If Opcao = "I" And (TxtDataMovimento = "" Or MVal(TxtDataMovimento) = 0) Then
        TxtDataMovimento = CStr(TblWorkEmp("Data"))
    End If
    TxtDataMovimento.SelStart = 0
    TxtDataMovimento.SelLength = Len(TxtDataMovimento)
    TxtDataMovimento.BackColor = &H80000016
End Sub
Private Sub TxtDataMovimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMovimento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataMovimento_LostFocus()
    TxtDataMovimento.BackColor = &H80000005
    If Len(TxtDataMovimento) <> 0 Then
        Set Foco = Me.TxtDataMovimento
        MascTip = "##/##/####": MascCpo = TxtDataMovimento: Mascara: TxtDataMovimento = MascRet
     End If
End Sub
Private Sub TxtEntSai_GotFocus()
    If TxtRegistro <> "" And TxtEntSai = "" Then TxtEntSai = "S"
    TxtEntSai.SelStart = 0
    TxtEntSai.SelLength = Len(TxtEntSai)
    TxtEntSai.BackColor = &H80000016
End Sub
Private Sub TxtEntSai_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEntSai_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If Not (KeyAscii = Asc("E") Or KeyAscii = Asc("S")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEntSai_LostFocus()
    TxtEntSai.BackColor = &H80000005
    If TxtRegistro <> "" Then
        If TxtTipoMovimento <> "" Then
            SQL = " SELECT Pagar,Receber FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Pagar = TblCons("Pagar")
            FlagReceber = TblCons("Receber")
            Set TblCons = Nothing
            If TxtEntSai = "E" And IsNull(Pagar) Then
                FraParcela.Visible = False: LblParcelaCalcular.Visible = False: TxtParcelaCalcular.Visible = False
                SQL = "DELETE VendaPedidoParcelaTmp "
                AbreTabela.SqlSELECT (SQL)
                DescricaoTipoMovimento
                Exit Sub
            End If
            If TxtEntSai = "S" And IsNull(FlagReceber) Then
                FraParcela.Visible = False: LblParcelaCalcular.Visible = False: TxtParcelaCalcular.Visible = False
                SQL = "DELETE VendaPedidoParcelaTmp "
                AbreTabela.SqlSELECT (SQL)
                DescricaoTipoMovimento
                Exit Sub
            End If
            FraParcela.Visible = True: LblParcelaCalcular.Visible = True: TxtParcelaCalcular.Visible = True
        DescricaoTipoMovimento
        End If
    End If
End Sub
Private Sub TxtIpi_GotFocus()
    TxtIpi.SelStart = 0
    TxtIpi.SelLength = Len(TxtIpi)
    TxtIpi.BackColor = &H80000016
End Sub
Private Sub TxtIpi_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIpi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Calcular
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIpi_LostFocus()
    TxtIpi.BackColor = &H80000005
    If Len(TxtIpi) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtIpi: Mascara: TxtIpi = MascRet
    End If
End Sub
Private Sub TxtIcms_GotFocus()
    TxtIcms.SelStart = 0
    TxtIcms.SelLength = Len(TxtIcms)
    TxtIcms.BackColor = &H80000016
End Sub
Private Sub TxtIcms_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcms_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcms_LostFocus()
    TxtIcms.BackColor = &H80000005
    If Len(TxtIcms) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtIcms: Mascara: TxtIcms = MascRet
    End If
End Sub
Private Sub TxtSegFrete_GotFocus()
    TxtSegFrete.SelStart = 0
    TxtSegFrete.SelLength = Len(TxtSegFrete)
    TxtSegFrete.BackColor = &H80000016
End Sub
Private Sub TxtSegFrete_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSegFrete_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSegFrete_LostFocus()
    TxtSegFrete.BackColor = &H80000005
    If Len(TxtSegFrete) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSegFrete: Mascara: TxtSegFrete = MascRet
    End If
End Sub
Private Sub TxtDespAces_GotFocus()
    If MVal(TxtDespAces) = 0 Then
        TxtDespAces = "0,00"
    End If
    TxtDespAces.SelStart = 0
    TxtDespAces.SelLength = Len(TxtDespAces)
    TxtDespAces.BackColor = &H80000016
End Sub
Private Sub TxtDespAces_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDespAces_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDespAces_LostFocus()
    TxtDespAces.BackColor = &H80000005
    MascTip = "999999999999#,##": MascCpo = TxtDespAces: Mascara: TxtDespAces = MascRet
    Calcular
End Sub
Private Sub TxtDesconto_GotFocus()
    TxtDesconto.SelStart = 0
    TxtDesconto.SelLength = Len(TxtDesconto)
    TxtDesconto.BackColor = &H80000016
End Sub
Private Sub TxtDesconto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDesconto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDesconto_LostFocus()
    TxtDesconto.BackColor = &H80000005
    If Len(TxtDesconto) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtDesconto: Mascara: TxtDesconto = MascRet
    End If
End Sub
Private Sub TxtBaseipi_GotFocus()
    TxtBaseIpi.SelStart = 0
    TxtBaseIpi.SelLength = Len(TxtBaseIpi)
    TxtBaseIpi.BackColor = &H80000016
End Sub
Private Sub TxtBaseipi_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBaseipi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBaseipi_LostFocus()
    TxtBaseIpi.BackColor = &H80000005
    If Len(TxtBaseIpi) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtBaseIpi: Mascara: TxtBaseIpi = MascRet
    End If
End Sub
Private Sub TxtBaseicms_GotFocus()
    TxtBaseIcms.SelStart = 0
    TxtBaseIcms.SelLength = Len(TxtBaseIcms)
    TxtBaseIcms.BackColor = &H80000016
End Sub
Private Sub TxtBaseicms_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBaseicms_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBaseicms_LostFocus()
    TxtBaseIcms.BackColor = &H80000005
    If Len(TxtBaseIcms) <> 0 Then
        TxtBaseIcms = PFormat(TxtBaseIcms, "999999999999#,##")
    End If
End Sub
Private Sub TxtBaseIcmsSt_GotFocus()
    TxtBaseIcmsSt.SelStart = 0
    TxtBaseIcmsSt.SelLength = Len(TxtBaseIcmsSt)
    TxtBaseIcmsSt.BackColor = &H80000016
End Sub
Private Sub TxtBaseIcmsSt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBaseIcmsSt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBaseIcmsSt_LostFocus()
    TxtBaseIcmsSt.BackColor = &H80000005
    If Len(TxtBaseIcmsSt) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtBaseIcmsSt: Mascara: TxtBaseIcmsSt = MascRet
    End If
End Sub
Private Sub TxtIcmsSt_GotFocus()
    TxtIcmsSt.SelStart = 0
    TxtIcmsSt.SelLength = Len(TxtIcmsSt)
    TxtIcmsSt.BackColor = &H80000016
End Sub
Private Sub TxtIcmsSt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsSt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcmsSt_LostFocus()
    TxtIcmsSt.BackColor = &H80000005
    If Len(TxtIcmsSt) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtIcmsSt: Mascara: TxtIcmsSt = MascRet
    End If
End Sub
Private Sub TxtBaseIcmsDevSt_GotFocus()
    TxtBaseIcmsDevSt.SelStart = 0
    TxtBaseIcmsDevSt.SelLength = Len(TxtBaseIcmsDevSt)
    TxtBaseIcmsDevSt.BackColor = &H80000016
End Sub
Private Sub TxtBaseIcmsDevSt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBaseIcmsDevSt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBaseIcmsDevSt_LostFocus()
    TxtBaseIcmsDevSt.BackColor = &H80000005
    If Len(TxtBaseIcmsDevSt) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtBaseIcmsDevSt: Mascara: TxtBaseIcmsDevSt = MascRet
    End If
End Sub
Private Sub TxtIcmsDevSt_GotFocus()
    TxtIcmsDevSt.SelStart = 0
    TxtIcmsDevSt.SelLength = Len(TxtIcmsDevSt)
    TxtIcmsDevSt.BackColor = &H80000016
End Sub
Private Sub TxtIcmsDevSt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsDevSt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcmsDevSt_LostFocus()
    TxtIcmsDevSt.BackColor = &H80000005
    If Len(TxtIcmsDevSt) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtIcmsDevSt: Mascara: TxtIcmsDevSt = MascRet
    End If
End Sub
Private Sub TxtVrServicos_GotFocus()
    TxtVrServicos.SelStart = 0
    TxtVrServicos.SelLength = Len(TxtVrServicos)
    TxtVrServicos.BackColor = &H80000016
End Sub
Private Sub TxtVrServicos_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVrServicos_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVrServicos_LostFocus()
    TxtVrServicos.BackColor = &H80000005
    If Len(TxtVrServicos) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtVrServicos: Mascara: TxtVrServicos = MascRet
    End If
End Sub
Private Sub txtVrIss_GotFocus()
    TxtVrIss.SelStart = 0
    TxtVrIss.SelLength = Len(TxtVrIss)
    TxtVrIss.BackColor = &H80000016
End Sub
Private Sub txtVrIss_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub txtVrIss_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub txtVrIss_LostFocus()
    TxtVrIss.BackColor = &H80000005
    If Len(TxtVrIss) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtVrIss: Mascara: TxtVrIss = MascRet
    End If
End Sub
Private Sub TxtOutrosDescontos_GotFocus()
    TxtOutrosDescontos.SelStart = 0
    TxtOutrosDescontos.SelLength = Len(TxtOutrosDescontos)
    TxtOutrosDescontos.BackColor = &H80000016
End Sub
Private Sub TxtOutrosDescontos_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOutrosDescontos_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOutrosDescontos_LostFocus()
    TxtOutrosDescontos.BackColor = &H80000005
    MascTip = "999999999999#,##": MascCpo = TxtOutrosDescontos: Mascara: TxtOutrosDescontos = MascRet
    Calcular
End Sub
Private Sub TxtValorContabil_Change()
    LblNavegacaoDescricao
End Sub
Private Sub TxtValorContabil_GotFocus()
    TxtValorContabil.SelStart = 0
    TxtValorContabil.SelLength = Len(TxtValorContabil)
    TxtValorContabil.BackColor = &H80000016
End Sub
Private Sub TxtValorContabil_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorContabil_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorContabil_LostFocus()
    TxtValorContabil.BackColor = &H80000005
    If Len(TxtValorContabil) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtValorContabil: Mascara: TxtValorContabil = MascRet
    End If
End Sub
Private Sub TxtValorTotal_Change()
    If Left(EmpresaBasica, 2) <= "50" Then
        TxtValorContabil = TxtValorTotal
    Else
        TxtValorContabil = "0,00"
    End If
    LblNavegacaoDescricao
End Sub
Private Sub TxtValorTotal_GotFocus()
    TxtValorTotal.SelStart = 0
    TxtValorTotal.SelLength = Len(TxtValorTotal)
    TxtValorTotal.BackColor = &H80000016
End Sub
Private Sub TxtValorTotal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorTotal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TxtUsuarioCadastro.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorTotal_LostFocus()
    TxtValorTotal.BackColor = &H80000005
    If Len(TxtValorTotal) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtValorTotal: Mascara: TxtValorTotal = MascRet
        CalcularParcela
    End If
End Sub
Private Sub TxtValorGlobal_GotFocus()
    TxtValorGlobal.SelStart = 0
    TxtValorGlobal.SelLength = Len(TxtValorGlobal)
    TxtValorGlobal.BackColor = &H80000016
End Sub
Private Sub TxtValorGlobal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorGlobal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TxtUsuarioCadastro.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorGlobal_LostFocus()
    TxtValorGlobal.BackColor = &H80000005
    If Len(TxtValorGlobal) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtValorGlobal: Mascara: TxtValorGlobal = MascRet
        CalcularParcela
    End If
End Sub
Private Sub TxtPesoliquido_GotFocus()
    TxtPesoLiquido.SelStart = 0
    TxtPesoLiquido.SelLength = Len(TxtPesoLiquido)
    TxtPesoLiquido.BackColor = &H80000016
End Sub
Private Sub TxtPesoliquido_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPesoliquido_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPesoliquido_LostFocus()
    TxtPesoLiquido.BackColor = &H80000005
    If Len(TxtPesoLiquido) <> 0 Then
        MascTip = "99999999#,###": MascCpo = TxtPesoLiquido: Mascara: TxtPesoLiquido = MascRet
    End If
End Sub
Private Sub TxtPesobruto_GotFocus()
    TxtPesoBruto.SelStart = 0
    TxtPesoBruto.SelLength = Len(TxtPesoBruto)
    TxtPesoBruto.BackColor = &H80000016
End Sub
Private Sub TxtPesobruto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPesobruto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPesobruto_LostFocus()
    TxtPesoBruto.BackColor = &H80000005
    If Len(TxtPesoBruto) <> 0 Then
        MascTip = "99999999#,###": MascCpo = TxtPesoBruto: Mascara: TxtPesoBruto = MascRet
    End If
End Sub
Private Sub TxtVolume_GotFocus()
    TxtVolume.SelStart = 0
    TxtVolume.SelLength = Len(TxtVolume)
    TxtVolume.BackColor = &H80000016
End Sub
Private Sub TxtVolume_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVolume_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVolume_LostFocus()
    TxtVolume.BackColor = &H80000005
    If Len(TxtVolume) <> 0 Then
        MascTip = "99999999#": MascCpo = TxtVolume: Mascara: TxtVolume = MascRet
    End If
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
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNumero_LostFocus()
    TxtNumero.BackColor = &H80000005
    If Len(TxtNumero) <> 0 Then
        MascTip = "999999#": MascCpo = TxtNumero: Mascara: TxtNumero = MascRet
    End If
End Sub
Private Sub TxtSerie_GotFocus()
    If TxtNota = "" Then TxtSerie = ""
    TxtSerie.SelStart = 0
    TxtSerie.SelLength = Len(TxtSerie)
    TxtSerie.BackColor = &H80000016
End Sub
Private Sub TxtSerie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSerie_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtSerie_LostFocus()
    TxtSerie.BackColor = &H80000005
End Sub
Private Sub TxtNota_GotFocus()
    TxtNota.SelStart = 0
    TxtNota.SelLength = Len(TxtNota)
    TxtNota.BackColor = &H80000016
End Sub
Private Sub TxtNota_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNota_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Opcao = "R" Then
            Botao_Gravar
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtNota = "" Then TxtEmitidoOk = "": TxtSerie = ""
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNota_LostFocus()
    TxtNota.BackColor = &H80000005
    If TxtNota = "" Then TxtEmitidoOk = "": TxtSerie = ""
    If Len(TxtNota) <> 0 Then
        MascTip = "######": MascCpo = TxtNota: Mascara: TxtNota = MascRet
        TxtEmitidoOk = "X"
    End If
End Sub
Private Sub TxtContabilCalcular_DblClick()
    If Trim(TxtContabilCalcular) = "" Then TxtContabilCalcular = "X":  Exit Sub
    If TxtContabilCalcular = "X" Then TxtContabilCalcular = "":  Exit Sub
End Sub
Private Sub TxtContabilCalcular_GotFocus()
    TxtContabilCalcular.SelStart = 0
    TxtContabilCalcular.SelLength = Len(TxtContabilCalcular)
    TxtContabilCalcular.BackColor = &H80000016
End Sub
Private Sub TxtContabilCalcular_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtContabilCalcular_DblClick: KeyAscii = 0
End Sub
Private Sub TxtContabilCalcular_LostFocus()
    TxtContabilCalcular.BackColor = &H80000005
    If TxtContabilCalcular = "X" Then
        TxtIpi.Locked = True
        TxtIcms.Locked = True
        TxtOutrosDescontos.Locked = True
        TxtSegFrete.Locked = True
        TxtDesconto.Locked = True
        TxtDespAces.Locked = True
        TxtBaseIpi.Locked = True
        TxtBaseIcms.Locked = True
        TxtBaseIcmsSt.Locked = True
        TxtIcmsSt.Locked = True
        TxtBaseIcmsDevSt.Locked = True
        TxtBaseIcms.Locked = True
        TxtIcmsDevSt.Locked = True
        TxtIcms.Locked = True
        TxtVrServicos.Locked = True
        TxtVrIss.Locked = True
        TxtOutrosDescontos.Locked = True
        TxtValorContabil.Locked = True
        TxtValorTotal.Locked = True
        TxtValorGlobal.Locked = True
    Else
        TxtIpi.Locked = False
        TxtIcms.Locked = False
        TxtOutrosDescontos.Locked = True
        TxtSegFrete.Locked = False
        TxtDesconto.Locked = False
        TxtDespAces.Locked = False
        TxtBaseIpi.Locked = False
        TxtBaseIcms.Locked = False
        TxtBaseIcmsSt.Locked = False
        TxtIcmsSt.Locked = False
        TxtBaseIcmsDevSt.Locked = False
        TxtIcmsDevSt.Locked = False
        TxtBaseIcms.Locked = False
        TxtIcms.Locked = False
        TxtVrServicos.Locked = False
        TxtVrServicos.Locked = False
        TxtOutrosDescontos.Locked = False
        TxtValorContabil.Locked = False
        TxtValorTotal.Locked = False
        TxtValorGlobal.Locked = False
    End If
End Sub
Private Sub TxtTipoMovimento_GotFocus()
    Screen.MousePointer = 0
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
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then TxtFrete.SetFocus
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTipoMovimento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        MascTip = "###": MascCpo = TxtTipoMovimento: Mascara: TxtTipoMovimento = MascRet
        DisplayComissao
        Sendkeys "{TAB}"
        Exit Sub
    End If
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
    If TxtEntSai = "" Then TxtEntSai = "S"
    On Error Resume Next
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '********************************************************************************************************
    If Not (IsNull(TblCons("Contabilidade"))) Then
        TipoContabil = True
    Else
        TipoContabil = False
        TxtValorContabil = "0,00"
    End If
    '********************************************************************************************************
    If Not (IsNull(TblCons("EstoqueFat"))) Then
        Ms_EstoqueOnLineOk = True
    Else
        Ms_EstoqueOnLineOk = False
    End If
    '********************************************************************************************************
    If Not (TblCons.EOF) Then
        LblTipoMovimentoDescricao.Caption = TblCons("Nome")
        If TxtEntSai = "S" And Not (TblCons("FaturarEntSai") = "S" Or IsNull(TblCons("FaturarEntSai"))) Then
           MsgBox "TIPO DE MOVIMENTO NÃO CORRESPONTE AO TIPO DE SAÍDAS", vbExclamation, "Atenção ! ! !"
           TxtCfop = "": TxtTipoMovimento = "": LblTipoMovimentoDescricao = "": TxtTipoMovimento.SetFocus: Exit Sub
        End If
        If TxtEntSai = "E" And Not (TblCons("FaturarEntSai") = "E" Or IsNull(TblCons("FaturarEntSai"))) Then
           MsgBox "TIPO DE MOVIMENTO NÃO CORRESPONTE AO TIPO DE ENTRADAS", vbExclamation, "Atenção ! ! !"
           TxtCfop = "": TxtTipoMovimento = "": LblTipoMovimentoDescricao = "": TxtTipoMovimento.SetFocus: Exit Sub
        End If
        If IntegracaoTerceiros = True Then Exit Sub
        If TxtEmpresa <= "50" Then
            If Left(TblCons("Cfop"), 1) <> TxtEntSai Then
                If TxtEntSai = "S" Then
                    MsgBox "CFOP NÃO CORRESPONTE AO TIPO DE SAÍDAS", vbExclamation, "Atenção ! ! !"
                    TxtCfop = "": TxtTipoMovimento = "": LblTipoMovimentoDescricao = "": TxtTipoMovimento.SetFocus: Exit Sub
                Else
                    MsgBox "CFOP NÃO CORRESPONTE AO TIPO DE ENTRADAS", vbExclamation, "Atenção ! ! !"
                    TxtCfop = "": TxtTipoMovimento = "": LblTipoMovimentoDescricao = "": TxtTipoMovimento.SetFocus: Exit Sub
                End If
            End If
        End If
        If TxtEntSai = "E" Then
            If ForaEstado = False Then
                TxtCfop = "1" + Mid(TblCons("Cfop"), 2)
            Else
                TxtCfop = "2" + Mid(TblCons("Cfop"), 2)
            End If
            If Right(Trim(LblDestinatarioDescricao), 1) = "-" Then TxtCfop = "1" + Mid(TblCons("Cfop"), 2)
            If Right(LblDestinatarioDescricao, 2) = "IM" Then
                TxtCfop = "3" + Mid(TblCons("Cfop"), 2)
            End If
        Else
            If ForaEstado = False Then
                TxtCfop = "5" + Mid(TblCons("Cfop"), 2)
            Else
                TxtCfop = "6" + Mid(TblCons("Cfop"), 2)
            End If
            If Right(Trim(LblDestinatarioDescricao), 1) = "-" Then TxtCfop = "5" + Mid(TblCons("Cfop"), 2)
            If Right(LblDestinatarioDescricao, 2) = "EX" Then
                TxtCfop = "7" + Mid(TblCons("Cfop"), 2)
            End If
        End If
        If Len(TxtCfop) <> 4 Then TxtCfop = ""
    Else
        LblTipoMovimentoDescricao.Caption = ""
        If TxtTipoMovimento <> "" Then
            MsgBox "TipoMovimento Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtTipoMovimento.SetFocus
            Exit Sub
        End If
    End If
    If Not (IsNull(TblCons("Outra_2"))) Then
        LblTipoMovimentoDescricao.Caption = LblTipoMovimentoDescricao.Caption + "-VENDA"
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    FraParcela.Visible = True: LblParcelaCalcular.Visible = True: TxtParcelaCalcular.Visible = True:
    Pagar = TblCons("Pagar")
    FlagReceber = TblCons("Receber")
    Set TblCons = Nothing
    If TxtEntSai = "E" And IsNull(Pagar) Then
        FraParcela.Visible = False: LblParcelaCalcular.Visible = False: TxtParcelaCalcular.Visible = False
        SQL = "DELETE VendaPedidoParcelaTmp "
        AbreTabela.SqlSELECT (SQL)
        Exit Sub
    End If
    If TxtEntSai = "S" And IsNull(FlagReceber) Then
        FraParcela.Visible = False: LblParcelaCalcular.Visible = False: TxtParcelaCalcular.Visible = False
        SQL = "DELETE VendaPedidoParcelaTmp "
        AbreTabela.SqlSELECT (SQL)
        Exit Sub
    End If
End Sub
Private Sub TxtCfop_GotFocus()
    Screen.MousePointer = 0
    MensStatusBar "[F1]-Grid"
    TxtCfop.SelStart = 0
    TxtCfop.SelLength = Len(TxtCfop)
    TxtCfop.BackColor = &H80000016
End Sub
Private Sub TxtCfop_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCfop = ""
        FocoPoint = True
        Set Foco = Me.TxtCfop
        FrmGridLivCFOP.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCfop_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCfop_LostFocus()
    TxtCfop.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCfop) <> 0 Then
        MascTip = "####": MascCpo = TxtCfop: Mascara: TxtCfop = MascRet
        DescricaoCfop
    End If
End Sub
Private Sub DescricaoCfop()
    On Error Resume Next
    SQL = "SELECT * FROM LivCfop WHERE Codigo = " + MSqlStr(TxtCfop)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCfopDescricao.Caption = TblCons("Nome")
        If TxtCfop = "" Then TxtCfop = TblCons("Cfop")
            CalcularParcela
    Else
        LblCfopDescricao.Caption = ""
        If TxtCfop <> "" Then
            MsgBox "Cfop Não Cadastrado : " + TxtCfop, vbExclamation, "Atenção ! ! !"
            TxtCfop = ""
            TxtCfop.SetFocus
            Exit Sub
        End If
    End If
    Set TblCons = Nothing
    If TxtCfop <> "0000" Then
        If TxtEntSai = "E" And Left(TxtCfop, 1) > "3" Then
            MsgBox "CFOP Invalido !!!", vbExclamation, "Atenção ! ! !"
            TxtCfop = ""
            TxtCfop.SetFocus
            Exit Sub
        End If
        If TxtEntSai = "S" And Left(TxtCfop, 1) < "5" Then
            MsgBox "CFOP Invalido !!!", vbExclamation, "Atenção ! ! !"
            TxtCfop = ""
            TxtCfop.SetFocus
            Exit Sub
        End If
    End If
    If OpcaoBase = "I" Or OpcaoBase = "A" Then
        If MicroEmpresa = True Then
           Ms = "CFOP PERMITIDO PARA MICRO EMPRESA" + Chr(13) + Chr(13)
           For A = 1 To CpoMeQtd
               If Right(TxtCfop, 3) = Left(CfopME(A), 3) Then Exit Sub
               Ms = Ms + Left(TxtCfop, 1) + CfopME(A) + vbCrLf
           Next A
           Msg = MsgBox(Ms + Chr(13) + Chr(13) + "Continuar mesmo sabendo da irregularidade ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
           If Msg = vbNo Then TxtTipoMovimento.SetFocus
           Exit Sub
        End If
    End If
End Sub
Private Sub TxtUsuarioCadastro_GotFocus()
    If TxtRegistro <> "" And TxtUsuarioCadastro = "" Then TxtUsuarioCadastro = UsuarioOracle
    TxtUsuarioCadastro.SelStart = 0
    TxtUsuarioCadastro.SelLength = Len(TxtUsuarioCadastro)
    TxtUsuarioCadastro.BackColor = &H80000016
End Sub
Private Sub TxtUsuarioCadastro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then
       TabNavegacao.Tab = 1:
       If (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And (Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949") Then
          TxtGridProduto(19).SetFocus
       Else
          TxtGridProduto(0).SetFocus
       End If
    End If
End Sub
Private Sub TxtUsuarioCadastro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
       TabNavegacao.Tab = TabNavegacao.Tab + 1
       If (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And (Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949") Then
          TxtGridProduto(19).SetFocus
       Else
          TxtGridProduto(0).SetFocus
       End If
       Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtUsuarioCadastro_LostFocus()
    TxtUsuarioCadastro.BackColor = &H8000000F
End Sub
Private Sub TxtPrazoCalc_GotFocus()
    TxtPrazoCalc.SelStart = 0
    TxtPrazoCalc.SelLength = Len(TxtPrazoCalc)
    TxtPrazoCalc.BackColor = &H80000016
End Sub
Private Sub TxtPrazoCalc_Change()
    TxtPrazo = TxtPrazoCalc
End Sub
Private Sub TxtPrazoCalc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPrazoCalc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtPrazoCalc <> "" Then
            Sendkeys "{TAB}"
        Else
            TxtDestinatario.SetFocus
        End If
        If MVal(TxtValorTotal) = 0 Then
            Sendkeys "{TAB}"
            Exit Sub
        End If
        Msg = MsgBox("Recalcular parcelas iguais de acordo com o Prazo específico ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
        If Msg = vbYes Then CalcularParcela
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPrazoCalc_LostFocus()
    TxtPrazoCalc.BackColor = &H80000005
End Sub
Private Sub TxtDataBaseFatura_GotFocus()
    If Opcao = "I" And (TxtDataBaseFatura = "" Or MVal(TxtDataBaseFatura) = 0) Then
        TxtDataBaseFatura = CStr(TblWorkEmp("Data"))
    End If
    TxtDataBaseFatura.SelStart = 0
    TxtDataBaseFatura.SelLength = Len(TxtDataBaseFatura)
    TxtDataBaseFatura.BackColor = &H80000016
End Sub
Private Sub TxtDataBaseFatura_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataBaseFatura_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    On Error Resume Next
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdParcela(0).SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataBaseFatura_LostFocus()
    TxtDataBaseFatura.BackColor = &H80000005
    If Len(TxtDataBaseFatura) <> 0 Then
        Set Foco = Me.TxtDataBaseFatura
        MascTip = "##/##/####": MascCpo = TxtDataBaseFatura: Mascara: TxtDataBaseFatura = MascRet
        If TxtDataBaseFatura <> DataBaseFatura Then
            CalcularPrazo
            CalcularParcela
            DisplayParcela
        End If
        LblNavegacaoDescricao
    End If
End Sub
Private Sub TxtFormaPgto_GotFocus()
    TabNavegacao.Tab = TxtFormaPgto.Tag
    MensStatusBar "[F1]-Grid"
    TxtFormaPgto.SelStart = 0
    TxtFormaPgto.SelLength = Len(TxtFormaPgto)
    TxtFormaPgto.BackColor = &H80000016
End Sub
Private Sub TxtFormaPgto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtFormaPgto = ""
        FocoPoint = True
        Set Foco = Me.TxtFormaPgto
        FrmGridFinFecCxTipo.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFormaPgto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFormaPgto_LostFocus()
    TxtFormaPgto.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtFormaPgto) <> 0 Then
        MascTip = "##": MascCpo = TxtFormaPgto: Mascara: TxtFormaPgto = MascRet
        DescricaoFormaPgto
    End If
End Sub
Private Sub DescricaoFormaPgto()
    SQL = "SELECT * FROM FinFecCxTipo WHERE Codigo = " + MSqlStr(TxtFormaPgto)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblFormaPgtoDescricao.Caption = TblCons("Nome")
    Else
        LblFormaPgtoDescricao.Caption = ""
        If TxtFormaPgto <> "" Then
            MsgBox "Forma Pgto Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TabNavegacao.Tab = 2
            TxtFormaPgto.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtLocal_GotFocus()
    TabNavegacao.Tab = TxtLocal.Tag
    MensStatusBar "[F1]-Grid"
    TxtLocal.SelStart = 0
    TxtLocal.SelLength = Len(TxtLocal)
    TxtLocal.BackColor = &H80000016
End Sub
Private Sub TxtLocal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtLocal = ""
        FocoPoint = True
        Set Foco = Me.TxtLocal
        Transfer = TblWorkEmp("Empresa")
        FrmGridCadLocCobranca.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLocal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtLocal = "00" Then
            MsgBox "FAVOR VINCULAR UM LOCAL", vbExclamation, "Atenção !!!"
            'TabNavegacao.Tab = 2
            'TxtLocal.SetFocus
            'Exit Sub
        End If
        If (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And (Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949") Then
           TabNavegacao.Tab = 3
           TxtObservacao.SetFocus
           Exit Sub
        End If
        If TxtObservacao.Enabled = True Then TabNavegacao.Tab = 3: TxtObservacao.SetFocus: Exit Sub
        If CmdFiscais(0).Enabled = True Then TabNavegacao.Tab = 4: CmdFiscais(0).SetFocus: Exit Sub
        If CmdComissao(0).Enabled = True Then TabNavegacao.Tab = 5: CmdComissao(0).SetFocus: Exit Sub
        CmdOkEfetivar.SetFocus: Exit Sub
    End If
    If KeyAscii = Asc("E") Or KeyAscii = Asc("C") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLocal_LostFocus()
     MensStatusBar ""
    If Len(TxtLocal) <> 0 Then
        If Not (TxtLocal = "EE" Or TxtLocal = "CC") Then
           MascTip = "##": MascCpo = TxtLocal: Mascara: TxtLocal = MascRet
        End If
        If TxtLocal = "EE" Then TxtLocal = TxtEmpresa
        If TxtLocal = "CC" Then
           SQL = "SELECT Local FROM " + TabelaDestinatario + " WHERE Codigo = " + MSqlStr(TxtDestinatario)
           Set TblConsCli = AbreTabela.SqlSELECT(SQL)
           If Not (TblConsCli.EOF) Then
              TxtLocal = TblConsCli("Local")
           End If
           Set TblConsCli = Nothing
        End If
        DescricaoLocal
    End If
End Sub
Private Sub DescricaoLocal()
    If TxtLocal = "00" Then
        LblLocalDescricao.Caption = "NÃO DEFINIDO"
        Exit Sub
    End If
    On Error Resume Next
    SQL = "SELECT * FROM CadLocCobranca "
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtLocal) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblLocalDescricao.Caption = TblCons("Nome")
    Else
        LblLocalDescricao.Caption = ""
        If TxtLocal <> "" Then
            If TabNavegacao.Tab >= 2 Then
               TabNavegacao.Tab = 2
            End If
            MsgBox "LOCAL Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtLocal = "00"
            LblLocalDescricao.Caption = "NÃO DEFINIDO"
            If TabNavegacao.Tab = 2 Then
                TxtLocal.SetFocus
            End If
            Exit Sub
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtObservacao_GotFocus()

    If TxtEntSai = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Tipo de Entrada ou Saida", vbExclamation, "Atenção ! ! !": TxtEntSai.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtEmpresa = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Empresa", vbExclamation, "Atenção ! ! !": TxtEmpresa.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtDestinatario = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Destinatario", vbExclamation, "Atenção ! ! !": TxtDestinatario.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtTipoMovimento = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Tipo de Movimento", vbExclamation, "Atenção ! ! !": TxtTipoMovimento.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtCfop = "" Then TabNavegacao.Tab = 0: MsgBox "Informe CFOP", vbExclamation, "Atenção ! ! !": TxtCfop.SetFocus: Screen.MousePointer = 0: Exit Sub
    ShifthPres = False
    TabNavegacao.Tab = TxtObservacao.Tag
    If Len(Observacao) <> 0 Then
        TxtObservacao = Observacao + "   " + TxtObservacao
    End If
    Observacao = ""
    MensStatusBar "[F1]-Grid"
    TxtObservacao.SelStart = 0
    TxtObservacao.SelLength = Len(TxtObservacao)
    TxtObservacao.BackColor = &H80000016
End Sub
Private Sub TxtObservacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        Observacao = TxtObservacao
        TxtObservacao = ""
        FocoPoint = True
        Set Foco = Me.TxtObservacao
        FrmGridVendaObservacao.Show
    End If
    If KeyCode = 16 And ShifthPres = False Then ShifthPres = True
End Sub
Private Sub TxtObservacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 And ShifthPres = True Then
       KeyAscii = Asc(vbCrLf)
       ShifthPres = False
       Exit Sub
    End If
    ShifthPres = False
    If KeyAscii = 13 Then KeyAscii = 0: CmdOkEfetivar.SetFocus: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtObservacao_LostFocus()
    MensStatusBar ""
    TxtObservacao.BackColor = &H80000005
    FormatarPres = UCase("TxtObservacao")
End Sub
Private Sub TxtObservacaoFiscal_GotFocus()
    TxtObservacaoFiscal.SelStart = 0
    TxtObservacaoFiscal.SelLength = Len(TxtObservacaoFiscal)
    TxtObservacaoFiscal.BackColor = &H80000016
End Sub
Private Sub TxtObservacaoFiscal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtObservacaoFiscal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 And ShifthPres = True Then
       KeyAscii = Asc(vbCrLf)
       ShifthPres = False
       Exit Sub
    End If
    ShifthPres = False
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtObservacaoFiscal_LostFocus()
    MensStatusBar ""
    TxtObservacaoFiscal.BackColor = &H80000005
    FormatarPres = UCase("TxtObservacaoFiscal")
End Sub
Private Sub TxtObservacaoDecreto_GotFocus()
    TxtObservacaoDecreto.SelStart = 0
    TxtObservacaoDecreto.SelLength = Len(TxtObservacaoDecreto)
    TxtObservacaoDecreto.BackColor = &H80000016
End Sub
Private Sub TxtObservacaoDecreto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtObservacaoDecreto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 And ShifthPres = True Then
       KeyAscii = Asc(vbCrLf)
       ShifthPres = False
       Exit Sub
    End If
    ShifthPres = False
    If KeyAscii = 13 Then KeyAscii = 0: CmdOkEfetivar.SetFocus: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtObservacaoDecreto_LostFocus()
    MensStatusBar ""
    TxtObservacaoDecreto.BackColor = &H80000005
    FormatarPres = UCase("TxtObservacaoDecreto")
End Sub
Private Sub CmdFormatar_Click()
    If FormatarPres = UCase("TxtObservacao") Then
       TxtObservacao.SetFocus
    End If
    If FormatarPres = UCase("TxtDescricaoComplementar") Then
       TxtDescricaoComplementar.SetFocus
    End If
End Sub
Private Sub MontaDecreto()
    On Error Resume Next
    If TxtRegistro = "" Then Exit Sub
    If TxtEntSai = "" Then TabNavegacao.Tab = 0: TxtEntSai.SetFocus: Exit Sub
    If TxtEmpresa = "" Then TabNavegacao.Tab = 0: TxtEmpresa.SetFocus: Exit Sub
    If TxtDestinatario = "" Then TabNavegacao.Tab = 0: TxtDestinatario.SetFocus: Exit Sub
    If TxtTipoMovimento = "" Then TabNavegacao.Tab = 0: TxtTipoMovimento.SetFocus: Exit Sub
    If TxtCfop = "" Then TabNavegacao.Tab = 0: TxtCfop.SetFocus: Exit Sub
    '****************************************************************************************************************************
    If MicroEmpresa = True Then
        Decreto = "[Fatutamento para EPP e/ou Micro Empresa Tributação Total de ICMS S/Aliquota de 18%]"
        GoTo 1000
    End If
    SQL = " SELECT CadProduto.Decreto AS Decreto " + Chr(13)
    SQL = SQL + " FROM  VendaPedidoItemTmp,CadProduto " + Chr(13)
    SQL = SQL + " WHERE VendaPedidoItemTmp.Produto = CadProduto.Codigo " + Chr(13)
    SQL = SQL + " GROUP BY CadProduto.Decreto" + Chr(13)
    SQL = SQL + " ORDER BY CadProduto.Decreto"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Decreto = ""
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '********************************************************************************************************************
            Chave = TblCons("Decreto") + "-" + Right(LblDestinatarioDescricao, 2) + "-" + TxtCfop
            '********************************************************************************************************************
            SQL = "SELECT Decreto FROM LivDepartamento WHERE Chave = " + MSqlStr(Chave)
            Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsDecreto.EOF) Then
                If Len(Decreto) > 0 And Not IsNull(TblConsDecreto("Decreto")) Then
                    Decreto = Decreto + "/" + Trim(MNull(TblConsDecreto("Decreto")))
                Else
                    Decreto = Trim(MNull(TblConsDecreto("Decreto")))
                End If
            End If
            Set TblConsDecreto = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Decreto = "[" + Trim(Decreto) + "]"
1000
    For A = 1 To 3
        TxtObservacao = Replace(TxtObservacao, Decreto, "")
    Next A
    TxtObservacao = Trim(TxtObservacao) + Decreto
    TxtObservacao = Replace(TxtObservacao, "[]", "")
End Sub
Private Sub TxtDescricaoComplementar_GotFocus()
    ShifthPres = False
    TabNavegacao.Tab = TxtDescricaoComplementar.Tag
    If Len(DescricaoComplementar) <> 0 Then
        TxtDescricaoComplementar = DescricaoComplementar + "   " + TxtDescricaoComplementar
    End If
    DescricaoComplementar = ""
    TxtDescricaoComplementar.SelStart = 0
    TxtDescricaoComplementar.SelLength = Len(TxtDescricaoComplementar)
    TxtDescricaoComplementar.BackColor = &H80000016
End Sub
Private Sub TxtDescricaoComplementar_KeyDown(KeyCode As Integer, Shift As Integer)
    'If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    'If KeyCode = vbKeyDown Then SendKeys "{TAB}"
    If KeyCode = 16 And ShifthPres = False Then ShifthPres = True
End Sub
Private Sub TxtDescricaoComplementar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 And ShifthPres = True Then
       KeyAscii = Asc(vbCrLf)
       ShifthPres = False
       Exit Sub
    End If
    ShifthPres = False
    If KeyAscii = 13 Then KeyAscii = 0: CmdOkEfetivar.SetFocus: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDescricaoComplementar_LostFocus()
    MensStatusBar ""
    TxtDescricaoComplementar.BackColor = &H80000005
    FormatarPres = UCase("TxtDescricaoComplementar")
End Sub
Private Sub TxtDescricaoComplementarOk_DblClick()
    If Trim(TxtDescricaoComplementarOk) = "" Then TxtDescricaoComplementarOk = "X": Sendkeys "{TAB}": Exit Sub
    If TxtDescricaoComplementarOk = "X" Then TxtDescricaoComplementarOk = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtDescricaoComplementarOk_GotFocus()
    TxtDescricaoComplementarOk.SelStart = 0
    TxtDescricaoComplementarOk.SelLength = Len(TxtDescricaoComplementarOk)
    TxtDescricaoComplementarOk.BackColor = &H80000016
End Sub
Private Sub TxtDescricaoComplementarOk_KeyDown(KeyCode As Integer, Shift As Integer)
    'If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    'If KeyCode = vbKeyDown Then SendKeys "{TAB}"
    If KeyCode = 16 And ShifthPres = False Then ShifthPres = True
End Sub
Private Sub TxtDescricaoComplementarOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtDescricaoComplementarOk_DblClick: KeyAscii = 0
End Sub
Private Sub TxtDescricaoComplementarOk_LostFocus()
    TxtDescricaoComplementarOk.BackColor = &H80000005
    If TxtDescricaoComplementarOk = "X" Then
        TxtDescricaoComplementar.Visible = True
        CmBuscarProduto.Visible = True
        TxtBaseIcmsSt.Locked = False
        TxtIcmsSt.Locked = False
        TxtBaseIcmsDevSt.Locked = False
        TxtIcmsDevSt.Locked = False
        TxtBaseIcms.Locked = False
        TxtIcms.Locked = False
        TxtValorTotal.Locked = False
        TxtBaseIpi.Locked = False
        TxtIpi.Locked = False
    Else
        TxtDescricaoComplementar.Visible = False
        CmBuscarProduto.Visible = False
        TxtBaseIcmsSt.Locked = True
        TxtIcmsSt.Locked = True
        TxtBaseIcmsDevSt.Locked = True
        TxtIcmsDevSt.Locked = True
        TxtBaseIcms.Locked = True
        TxtIcms.Locked = True
        TxtValorTotal.Locked = True
        TxtBaseIpi.Locked = True
        TxtIpi.Locked = True
    End If
End Sub
Private Sub TxtComplemento_Change()
    If InStr(TxtDescricaoComplementar, "REF.NF:") = 0 Then
        TxtDescricaoComplementar = TxtDescricaoComplementar + vbCrLf + " REF.NF:??????"
    End If
End Sub
Private Sub TxtComplemento_DblClick()
    If Trim(TxtComplemento) = "" Then TxtComplemento = "X": Sendkeys "{TAB}": Exit Sub
    If TxtComplemento = "X" Then TxtComplemento = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtComplemento_GotFocus()
    TxtComplemento.SelStart = 0
    TxtComplemento.SelLength = Len(TxtComplemento)
    TxtComplemento.BackColor = &H80000016
End Sub
Private Sub TxtComplemento_KeyDown(KeyCode As Integer, Shift As Integer)
    'If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    'If KeyCode = vbKeyDown Then SendKeys "{TAB}"
    If KeyCode = 16 And ShifthPres = False Then ShifthPres = True
End Sub
Private Sub TxtComplemento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtComplemento_DblClick: KeyAscii = 0
End Sub
Private Sub TxtComplemento_LostFocus()
    TxtComplemento.BackColor = &H80000005
    If TxtComplemento = "X" Then
        TxtDescricaoComplementarOk = "X"
        TxtDescricaoComplementar.Visible = True
        CmBuscarProduto.Visible = True
        TxtBaseIcmsSt.Locked = False
        TxtIcmsSt.Locked = False
        TxtBaseIcmsDevSt.Locked = False
        TxtIcmsDevSt.Locked = False
        TxtBaseIcms.Locked = False
        TxtIcms.Locked = False
        TxtValorTotal.Locked = False
        TxtBaseIpi.Locked = False
        TxtIpi.Locked = False
    Else
        TxtDescricaoComplementar.Visible = False
        CmBuscarProduto.Visible = False
        TxtBaseIcmsSt.Locked = True
        TxtIcmsSt.Locked = True
        TxtBaseIcmsDevSt.Locked = True
        TxtIcmsDevSt.Locked = True
        TxtBaseIcms.Locked = True
        TxtIcms.Locked = True
        TxtValorTotal.Locked = True
        TxtBaseIpi.Locked = True
        TxtIpi.Locked = True
    End If
End Sub
Private Sub TxtRegFiscal_GotFocus()
    If TxtRegFiscal = "" Or MVal(TxtRegFiscal) <> 0 Then TxtRegFiscal = TxtEmpresa + Format(TxtDataPedido, "MMYY") + Right(TxtRegistro, 4)
    TxtRegFiscal.SelStart = 0
    TxtRegFiscal.SelLength = Len(TxtRegFiscal)
    TxtRegFiscal.BackColor = &H80000016
End Sub
Private Sub TxtRegFiscal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegFiscal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegFiscal_LostFocus()
    TxtRegFiscal.BackColor = &H80000005
    If Len(TxtRegFiscal) <> 0 Then
        MascTip = "##########": MascCpo = TxtRegFiscal: Mascara: TxtRegFiscal = MascRet
    End If
End Sub
Private Sub CmBuscarProduto_Click()
    If TxtDescricaoComplementar = "" Then
        SQL = "SELECT Nome FROM VendaPedidoItemTmp ORDER BY Produto"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
           TxtDescricaoComplementar = TblCons("Nome")
           TxtDescricaoComplementar.SelLength = Len(TxtDescricaoComplementar)
           TxtDescricaoComplementar.SetFocus
        End If
        Set TblCons = Nothing
    End If
End Sub
Private Sub TxtConferidoOk_DblClick()
    If Trim(TxtConferidoOk) = "" Then TxtConferidoOk = "X": Sendkeys "{TAB}": Exit Sub
    If TxtConferidoOk = "X" Then TxtConferidoOk = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtConferidoOk_GotFocus()
    TxtConferidoOk.SelStart = 0
    TxtConferidoOk.SelLength = Len(TxtConferidoOk)
    TxtConferidoOk.BackColor = &H80000016
End Sub
Private Sub TxtConferidoOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtConferidoOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtConferidoOk_DblClick: KeyAscii = 0
End Sub
Private Sub TxtConferidoOk_LostFocus()
    TxtConferidoOk.BackColor = &H80000005
End Sub
Private Sub TxtEmitidoOk_DblClick()
    If Trim(TxtEmitidoOk) = "" Then TxtEmitidoOk = "X": Sendkeys "{TAB}": Exit Sub
    If TxtEmitidoOk = "X" Then TxtEmitidoOk = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEmitidoOk_GotFocus()
    TxtEmitidoOk.SelStart = 0
    TxtEmitidoOk.SelLength = Len(TxtEmitidoOk)
    TxtEmitidoOk.BackColor = &H80000016
End Sub
Private Sub TxtEmitidoOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmitidoOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtEmitidoOk_DblClick: KeyAscii = 0
End Sub
Private Sub TxtEmitidoOk_LostFocus()
    TxtEmitidoOk.BackColor = &H80000005
End Sub
Private Sub TxtBoletoOk_DblClick()
    If Trim(TxtBoletoOk) = "" Then TxtBoletoOk = "X": Sendkeys "{TAB}": Exit Sub
    If TxtBoletoOk = "X" Then TxtBoletoOk = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtBoletoOk_GotFocus()
    TxtBoletoOk.SelStart = 0
    TxtBoletoOk.SelLength = Len(TxtBoletoOk)
    TxtBoletoOk.BackColor = &H80000016
End Sub
Private Sub TxtBoletoOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBoletoOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtBoletoOk_DblClick: KeyAscii = 0
End Sub
Private Sub TxtBoletoOk_LostFocus()
    TxtBoletoOk.BackColor = &H80000005
End Sub
Private Sub TxtFaturaOk_DblClick()
    If Trim(TxtFaturaOk) = "" Then TxtFaturaOk = "X": Sendkeys "{TAB}": Exit Sub
    If TxtFaturaOk = "X" Then TxtFaturaOk = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtFaturaOk_GotFocus()
    TxtFaturaOk.SelStart = 0
    TxtFaturaOk.SelLength = Len(TxtFaturaOk)
    TxtFaturaOk.BackColor = &H80000016
End Sub
Private Sub TxtFaturaOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFaturaOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtFaturaOk_DblClick: KeyAscii = 0
End Sub
Private Sub TxtFaturaOk_LostFocus()
    TxtFaturaOk.BackColor = &H80000005
End Sub
Private Sub TxtEstoqueOk_DblClick()
    If Trim(TxtEstoqueOk) = "" Then TxtEstoqueOk = "X": Sendkeys "{TAB}": Exit Sub
    If TxtEstoqueOk = "X" Then TxtEstoqueOk = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEstoqueOk_GotFocus()
    TxtEstoqueOk.SelStart = 0
    TxtEstoqueOk.SelLength = Len(TxtEstoqueOk)
    TxtEstoqueOk.BackColor = &H80000016
End Sub
Private Sub TxtEstoqueOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEstoqueOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtEstoqueOk_DblClick: KeyAscii = 0
End Sub
Private Sub TxtEstoqueOk_LostFocus()
    TxtEstoqueOk.BackColor = &H80000005
End Sub
Private Sub TxtGemsOK_DblClick()
    If Trim(TxtGemsOK) = "" Then TxtGemsOK = "X": Sendkeys "{TAB}": Exit Sub
    If TxtGemsOK = "X" Then TxtGemsOK = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtGemsOK_GotFocus()
    TxtGemsOK.SelStart = 0
    TxtGemsOK.SelLength = Len(TxtGemsOK)
    TxtGemsOK.BackColor = &H80000016
End Sub
Private Sub TxtGemsOK_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGemsOK_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtGemsOK_DblClick: KeyAscii = 0
End Sub
Private Sub TxtGemsOK_LostFocus()
    TxtGemsOK.BackColor = &H80000005
End Sub
Private Sub TxtReceberOk_DblClick()
    If Trim(TxtReceberOk) = "" Then TxtReceberOk = "X": Sendkeys "{TAB}": Exit Sub
    If TxtReceberOk = "X" Then TxtReceberOk = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtReceberOk_GotFocus()
    TxtReceberOk.SelStart = 0
    TxtReceberOk.SelLength = Len(TxtReceberOk)
    TxtReceberOk.BackColor = &H80000016
End Sub
Private Sub TxtReceberOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtReceberOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtReceberOk_DblClick: KeyAscii = 0
End Sub
Private Sub TxtReceberOk_LostFocus()
    TxtReceberOk.BackColor = &H80000005
End Sub
Private Sub TxtDuplicataOk_DblClick()
    If Trim(TxtDuplicataOk) = "" Then TxtDuplicataOk = "X": Sendkeys "{TAB}": Exit Sub
    If TxtDuplicataOk = "X" Then TxtDuplicataOk = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtDuplicataOk_GotFocus()
    TxtDuplicataOk.SelStart = 0
    TxtDuplicataOk.SelLength = Len(TxtDuplicataOk)
    TxtDuplicataOk.BackColor = &H80000016
End Sub
Private Sub TxtDuplicataOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDuplicataOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtDuplicataOk_DblClick: KeyAscii = 0
End Sub
Private Sub TxtDuplicataOk_LostFocus()
    TxtDuplicataOk.BackColor = &H80000005
End Sub
Private Sub TxtCanceladoOk_DblClick()
    If Trim(TxtCanceladoOk) = "" Then TxtCanceladoOk = "X": Sendkeys "{TAB}": Exit Sub
    If TxtCanceladoOk = "X" Then TxtCanceladoOk = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCanceladoOk_GotFocus()
    TxtCanceladoOk.SelStart = 0
    TxtCanceladoOk.SelLength = Len(TxtCanceladoOk)
    TxtCanceladoOk.BackColor = &H80000016
End Sub
Private Sub TxtCanceladoOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCanceladoOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCanceladoOk_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCanceladoOk_LostFocus()
    TxtCanceladoOk.BackColor = &H80000005
    If TxtCanceladoOk = "X" Then
        TxtFiscaisCalcular = ""
        SQL = " UPDATE VendaPedidoFiscaisTmp SET "
        SQL = SQL + " Aliquota = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " IcmsBase = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IcmsST = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IcmsIsento = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IcmsOutras = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IcmsImposto = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiBase = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiIsento = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiOutras = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiCredito = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiImposto = " + MSqlStr("0") + " " + Chr(13)
        TxtSegFrete = ""
        TxtDespAces = ""
        TxtDesconto = ""
        TxtBaseIcms = ""
        TxtBaseIcmsSt = ""
        TxtIcms = ""
        TxtBaseIcmsDevSt = ""
        TxtIcmsDevSt = ""
        TxtIpi = ""
        TxtIcmsSt = ""
        TxtVrServicos = ""
        TxtVrIss = ""
        TxtOutrosDescontos = ""
        TxtValorContabil = ""
        TxtValorTotal = ""
        TxtValorGlobal = ""
        TxtContabilCalcular = ""
        TxtFiscaisCalcular = ""
        AbreTabela.SqlSELECT (SQL)
        TxtContabilCalcular = ""
        DisplayFiscais
    End If
End Sub
Private Sub LblNavegacaoDescricao()
    If TxtRegistro <> "" Then
        LblNavegacao = "REGISTRO:" + TxtRegistro + "   DATA:" + TxtDataPedido + "  VR.CONTABIL : " + Trim(TxtValorContabil) + "  VR.TOTAL : " + Trim(TxtValorTotal)
    Else
        LblNavegacao = ""
    End If
End Sub
Private Sub PosicionarGrid()
    '****************************************************************************************************************************
    '********************************************* PRODUTO **********************************************************************
    '****************************************************************************************************************************
    PosL = 360
    ScrollProduto.Min = 60
    ScrollProduto.Value = 60
    ScrollProduto.Max = 60
    For A = 0 To 20
        TxtGridProduto(A).Alignment = DBGridProduto.Columns(A).Alignment
        TxtGridProduto(A).Top = 0
        TxtGridProduto(A).Left = PosL
        TxtGridProduto(A).Width = DBGridProduto.Columns(A).Width
        ScrollProduto.Max = ScrollProduto.Max + DBGridProduto.Columns(A).Width
        PosL = PosL + DBGridProduto.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraProdutoTab.Caption = ""
    FraProduto.Caption = ""
    FraProdutoBase.Caption = ""
    FraProdutoNavega.Caption = ""
    FraProdutoDados.Caption = ""
    FraProdutoBase.BorderStyle = 0
    FraProdutoNavega.BorderStyle = 0
    FraProdutoDados.BorderStyle = 0
    FraProdutoBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridProduto.Left = 100
    DBGridProduto.Top = 50
    DBGridProduto.Height = 1420
    DBGridProduto.Width = DBGridProduto.Width
    '****************************************************************************************************************************
    FraProduto.Left = 100
    FraProduto.Top = 150
    FraProduto.Height = 2800
    FraProduto.Width = 10300
    '****************************************************************************************************************************
    FraProdutoBase.Left = 500
    FraProdutoBase.Top = 120
    FraProdutoBase.Height = 2100
    FraProdutoBase.Width = 9600
    '****************************************************************************************************************************
    FraProdutoNavega.Left = 0
    FraProdutoNavega.Top = 0
    FraProdutoNavega.Height = 1500
    FraProdutoNavega.Width = DBGridProduto.Width + 200
    '****************************************************************************************************************************
    FraProdutoDados.Left = 60
    FraProdutoDados.Top = 1500
    FraProdutoDados.Height = 500
    FraProdutoDados.Width = DBGridProduto.Width + 200
    '****************************************************************************************************************************
    FraProdutoBotao.Left = 1000
    FraProdutoBotao.Top = 2300
    FraProdutoBotao.Height = 400
    FraProdutoBotao.Width = 1300
    '****************************************************************************************************************************
    CmdProdutoFirst.Left = 100
    CmdProdutoFirst.Top = 500
    CmdProdutoFirst.Height = 300
    CmdProdutoFirst.Width = 300
    '****************************************************************************************************************************
    CmdProdutoPrevious.Left = 100
    CmdProdutoPrevious.Top = 800
    CmdProdutoPrevious.Height = 300
    CmdProdutoPrevious.Width = 300
    '****************************************************************************************************************************
    CmdProdutoNext.Left = 100
    CmdProdutoNext.Top = 1100
    CmdProdutoNext.Height = 300
    CmdProdutoNext.Width = 300
    '****************************************************************************************************************************
    CmdProdutoLast.Left = 100
    CmdProdutoLast.Top = 1400
    CmdProdutoLast.Height = 300
    CmdProdutoLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* PARCELA **********************************************************************
    '****************************************************************************************************************************
    PosL = 360
    ScrollParcela.Min = 60
    ScrollParcela.Value = 60
    ScrollParcela.Max = 60
    For A = 0 To 9
        TxtGridParcela(A).Alignment = DBGridParcela.Columns(A).Alignment
        TxtGridParcela(A).Top = 0
        TxtGridParcela(A).Left = PosL
        TxtGridParcela(A).Width = DBGridParcela.Columns(A).Width
        ScrollParcela.Max = ScrollParcela.Max + DBGridParcela.Columns(A).Width
        PosL = PosL + DBGridParcela.Columns(A).Width
    Next A
    FraParcelaTab.Caption = ""
    FraParcela.Caption = ""
    FraParcelaBase.Caption = ""
    FraParcelaNavega.Caption = ""
    FraParcelaDados.Caption = ""
    FraParcelaBase.BorderStyle = 0
    FraParcelaNavega.BorderStyle = 0
    FraParcelaDados.BorderStyle = 0
    FraParcelaBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridParcela.Left = 100
    DBGridParcela.Top = 50
    DBGridParcela.Height = 1420
    DBGridParcela.Width = DBGridParcela.Width
    '****************************************************************************************************************************
    FraParcela.Left = 100
    FraParcela.Top = 150
    FraParcela.Height = 2800
    FraParcela.Width = 10300
    '****************************************************************************************************************************
    FraParcelaBase.Left = 500
    FraParcelaBase.Top = 120
    FraParcelaBase.Height = 2100
    FraParcelaBase.Width = 9600
    '****************************************************************************************************************************
    FraParcelaNavega.Left = 0
    FraParcelaNavega.Top = 0
    FraParcelaNavega.Height = 1500
    FraParcelaNavega.Width = DBGridParcela.Width + 100
    '****************************************************************************************************************************
    FraParcelaDados.Left = 0
    FraParcelaDados.Top = 1500
    FraParcelaDados.Height = 500
    FraParcelaDados.Width = DBGridParcela.Width + 100
    '****************************************************************************************************************************
    FraParcelaBotao.Left = 1000
    FraParcelaBotao.Top = 2300
    FraParcelaBotao.Height = 400
    FraParcelaBotao.Width = 1300
    '****************************************************************************************************************************
    CmdParcelaFirst.Left = 100
    CmdParcelaFirst.Top = 500
    CmdParcelaFirst.Height = 300
    CmdParcelaFirst.Width = 300
    '****************************************************************************************************************************
    CmdParcelaPrevious.Left = 100
    CmdParcelaPrevious.Top = 800
    CmdParcelaPrevious.Height = 300
    CmdParcelaPrevious.Width = 300
    '****************************************************************************************************************************
    CmdParcelaNext.Left = 100
    CmdParcelaNext.Top = 1100
    CmdParcelaNext.Height = 300
    CmdParcelaNext.Width = 300
    '****************************************************************************************************************************
    CmdParcelaLast.Left = 100
    CmdParcelaLast.Top = 1400
    CmdParcelaLast.Height = 300
    CmdParcelaLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* FISCAIS **********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollFiscais.Min = 0
    ScrollFiscais.Value = 0
    ScrollFiscais.Max = 60
    For A = 0 To 11
        TxtGridFiscais(A).Alignment = DBGridFiscais.Columns(A).Alignment
        TxtGridFiscais(A).Top = 0
        TxtGridFiscais(A).Left = PosL
        TxtGridFiscais(A).Width = DBGridFiscais.Columns(A).Width
        ScrollFiscais.Max = ScrollFiscais.Max + DBGridFiscais.Columns(A).Width
        PosL = PosL + DBGridFiscais.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraFiscaisPrincipal.Caption = ""
    FraFiscais.Caption = ""
    FraFiscaisBase.Caption = ""
    FraFiscaisNavega.Caption = ""
    FraFiscaisDados.Caption = ""
    FraFiscaisBase.BorderStyle = 0
    FraFiscaisNavega.BorderStyle = 0
    FraFiscaisDados.BorderStyle = 0
    FraFiscaisBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridFiscais.Left = 100
    DBGridFiscais.Top = 50
    DBGridFiscais.Height = 1420
    DBGridFiscais.Width = DBGridFiscais.Width + 1500
    '****************************************************************************************************************************
    FraFiscais.Left = 100
    FraFiscais.Top = 150
    FraFiscais.Height = 2800
    FraFiscais.Width = 10300
    '****************************************************************************************************************************
    FraFiscaisBase.Left = 500
    FraFiscaisBase.Top = 120
    FraFiscaisBase.Height = 2100
    FraFiscaisBase.Width = 9600
    '****************************************************************************************************************************
    FraFiscaisNavega.Left = 0
    FraFiscaisNavega.Top = 0
    FraFiscaisNavega.Height = 1500
    FraFiscaisNavega.Width = DBGridFiscais.Width + 100
    '****************************************************************************************************************************
    FraFiscaisDados.Left = 0
    FraFiscaisDados.Top = 1500
    FraFiscaisDados.Height = 500
    FraFiscaisDados.Width = DBGridFiscais.Width + 100
    '****************************************************************************************************************************
    FraFiscaisBotao.Left = 1000
    FraFiscaisBotao.Top = 2300
    FraFiscaisBotao.Height = 400
    FraFiscaisBotao.Width = 950
    '****************************************************************************************************************************
    CmdFiscaisFirst.Left = 100
    CmdFiscaisFirst.Top = 500
    CmdFiscaisFirst.Height = 300
    CmdFiscaisFirst.Width = 300
    '****************************************************************************************************************************
    CmdFiscaisPrevious.Left = 100
    CmdFiscaisPrevious.Top = 800
    CmdFiscaisPrevious.Height = 300
    CmdFiscaisPrevious.Width = 300
    '****************************************************************************************************************************
    CmdFiscaisNext.Left = 100
    CmdFiscaisNext.Top = 1100
    CmdFiscaisNext.Height = 300
    CmdFiscaisNext.Width = 300
    '****************************************************************************************************************************
    CmdFiscaisLast.Left = 100
    CmdFiscaisLast.Top = 1400
    CmdFiscaisLast.Height = 300
    CmdFiscaisLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* COMISSAO *********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollComissao.Min = 0
    ScrollComissao.Value = 0
    ScrollComissao.Max = 0
    For A = 0 To 4
        TxtGridComissao(A).Alignment = DBGridComissao.Columns(A).Alignment
        TxtGridComissao(A).Top = 0
        TxtGridComissao(A).Left = PosL
        TxtGridComissao(A).Width = DBGridComissao.Columns(A).Width
        ScrollComissao.Max = ScrollComissao.Max + DBGridComissao.Columns(A).Width
        PosL = PosL + DBGridComissao.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraComissaoPrincipal.Caption = ""
    FraComissao.Caption = ""
    FraComissaoBase.Caption = ""
    FraComissaoNavega.Caption = ""
    FraComissaoDados.Caption = ""
    FraComissaoBase.BorderStyle = 0
    FraComissaoNavega.BorderStyle = 0
    FraComissaoDados.BorderStyle = 0
    FraComissaoBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridComissao.Left = 100
    DBGridComissao.Top = 50
    DBGridComissao.Height = 1420
    DBGridComissao.Width = DBGridComissao.Width
    '****************************************************************************************************************************
    FraComissao.Left = 100
    FraComissao.Top = 150
    FraComissao.Height = 2800
    FraComissao.Width = 10300
    '****************************************************************************************************************************
    FraComissaoBase.Left = 500
    FraComissaoBase.Top = 120
    FraComissaoBase.Height = 2100
    FraComissaoBase.Width = 9600
    '****************************************************************************************************************************
    FraComissaoNavega.Left = 0
    FraComissaoNavega.Top = 0
    FraComissaoNavega.Height = 1500
    FraComissaoNavega.Width = DBGridComissao.Width + 100
    '****************************************************************************************************************************
    FraComissaoDados.Left = 0
    FraComissaoDados.Top = 1500
    FraComissaoDados.Height = 500
    FraComissaoDados.Width = DBGridComissao.Width + 100
    '****************************************************************************************************************************
    FraComissaoBotao.Left = 1000
    FraComissaoBotao.Top = 2300
    FraComissaoBotao.Height = 400
    FraComissaoBotao.Width = 950
    '****************************************************************************************************************************
    CmdComissaoFirst.Left = 100
    CmdComissaoFirst.Top = 500
    CmdComissaoFirst.Height = 300
    CmdComissaoFirst.Width = 300
    '****************************************************************************************************************************
    CmdComissaoPrevious.Left = 100
    CmdComissaoPrevious.Top = 800
    CmdComissaoPrevious.Height = 300
    CmdComissaoPrevious.Width = 300
    '****************************************************************************************************************************
    CmdComissaoNext.Left = 100
    CmdComissaoNext.Top = 1100
    CmdComissaoNext.Height = 300
    CmdComissaoNext.Width = 300
    '****************************************************************************************************************************
    CmdComissaoLast.Left = 100
    CmdComissaoLast.Top = 1400
    CmdComissaoLast.Height = 300
    CmdComissaoLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* SERVICO **********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollServico.Min = 0
    ScrollServico.Value = 0
    ScrollServico.Max = 0
    For A = 0 To 12
        TxtGridServico(A).Alignment = DBGridServico.Columns(A).Alignment
        TxtGridServico(A).Top = 0
        TxtGridServico(A).Left = PosL
        TxtGridServico(A).Width = DBGridServico.Columns(A).Width
        If ScrollServico.Max + DBGridServico.Columns(A).Width > 32767 Then
           ScrollServico.Max = 32767
        Else
           ScrollServico.Max = ScrollServico.Max + DBGridServico.Columns(A).Width
        End If
        PosL = PosL + DBGridServico.Columns(A).Width
    Next A
'***********************************************************
    FraServicoPrincipal.Caption = ""
    FraServico.Caption = ""
    FraServicoBase.Caption = ""
    FraServicoNavega.Caption = ""
    FraServicoDados.Caption = ""
    FraServicoBase.BorderStyle = 0
    FraServicoNavega.BorderStyle = 0
    FraServicoDados.BorderStyle = 0
    FraServicoBotao.BorderStyle = 0
'***********************************************************
    DBGridServico.Left = 100
    DBGridServico.Top = 50
    DBGridServico.Height = 1500
    DBGridServico.Width = PosL
'***********************************************************
    FraServico.Left = 100
    FraServico.Top = 150
    FraServico.Height = 2800
    FraServico.Width = 10300
'***********************************************************
    FraServicoBase.Left = 700
    FraServicoBase.Top = 120
    FraServicoBase.Height = 2100
    FraServicoBase.Width = PosL + 100
'***********************************************************
    FraServicoNavega.Left = 0
    FraServicoNavega.Top = 0
    FraServicoNavega.Height = 1550
    FraServicoNavega.Width = PosL + 200
'***********************************************************
    FraServicoDados.Left = 0
    FraServicoDados.Top = 1600
    FraServicoDados.Height = 500
    FraServicoDados.Width = PosL + 200
'***********************************************************
    FraServicoBotao.Left = 1000
    FraServicoBotao.Top = 2300
    FraServicoBotao.Height = 400
    FraServicoBotao.Width = 1300
'***********************************************************
    CmdServicoFirst.Left = 100
    CmdServicoFirst.Top = 500
    CmdServicoFirst.Height = 300
    CmdServicoFirst.Width = 300
'***********************************************************
    CmdServicoPrevious.Left = 100
    CmdServicoPrevious.Top = 800
    CmdServicoPrevious.Height = 300
    CmdServicoPrevious.Width = 300
'***********************************************************
    CmdServicoNext.Left = 100
    CmdServicoNext.Top = 1100
    CmdServicoNext.Height = 300
    CmdServicoNext.Width = 300
'***********************************************************
    CmdServicoLast.Left = 100
    CmdServicoLast.Top = 1400
    CmdServicoLast.Height = 300
    CmdServicoLast.Width = 300
'***********************************************************
    CmdServicoScroll.Left = 500
'***********************************************************
End Sub
Private Sub ScrollProduto_Change()
    FraProdutoNavega.Left = -ScrollProduto.Value + 60
    FraProdutoDados.Left = -ScrollProduto.Value + 120
End Sub
Private Sub ScrollParcela_Change()
    FraParcelaNavega.Left = -ScrollParcela.Value + 60
    FraParcelaDados.Left = -ScrollParcela.Value + 60
End Sub
Private Sub ScrollFiscais_Change()
    FraFiscaisNavega.Left = -ScrollFiscais.Value + 60
    FraFiscaisDados.Left = -ScrollFiscais.Value + 60
End Sub
Private Sub ScrollComissao_Change()
    '****************************************************************************************************************************
    '********************************************* COMISSAO *********************************************************************
    '****************************************************************************************************************************
    FraComissaoNavega.Left = -ScrollComissao.Value
    FraComissaoDados.Left = -ScrollComissao.Value
End Sub
Private Sub ScrollServico_Change()
    '****************************************************************************************************************************
    '********************************************* SERVICO **********************************************************************
    '****************************************************************************************************************************
    FraServicoNavega.Left = -ScrollServico.Value
    FraServicoDados.Left = -ScrollServico.Value
End Sub
'*********************************************************************************************************************************
'************************************************** PRODUTO **********************************************************************
'*********************************************************************************************************************************
Private Sub CmdProduto_GotFocus(Index As Integer)
    ScrollProduto.Value = 60
    FraProdutoNavega.Left = -ScrollProduto.Value + 60
    If MVal(TxtGridProduto(0)) = 0 Then
        For A = 0 To 20
            TxtGridProduto(A) = ""
        Next A
    End If
End Sub
Private Sub CmdProduto_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdProduto_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then CmdProduto(Index).SetFocus
End Sub
Private Sub CmdProduto_Click(Index As Integer)
     If Index = 2 Then
         AjustarIcms
         Calcular
         DisplayProduto
         Exit Sub
     End If
     If Index = 3 Then
         If TxtGridProduto(0) = "" Then
             MsgBox "Selecione um Produto Cabeça", vbExclamation, "Atenção ! ! !"
             TxtGridProduto(0).SetFocus
             Exit Sub
         End If
         If MVal(TxtGridProduto(3)) = 0 Then
             MsgBox "Informe a Quantidade do Produto Cabeça ", vbExclamation, "Atenção ! ! !"
             TxtGridProduto(3).SetFocus
             Exit Sub
         End If
         AjustarSubItem = True
         Transfer = "PEDIDO: " + TxtRegistro + "@" + TxtGridProduto(0) + " " + TxtGridProduto(1) + "  QTD:" + TxtGridProduto(3) + " " + TxtGridProduto(2) + "   VLR:" + TxtGridProduto(5)
         Me.Hide
         Set Foco = TxtGridProduto(5)
         FrmDisplayFormula.Show
         Exit Sub
     End If
     If (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And (Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949") Then
        If TxtGridProduto(19) = "" Then TxtGridProduto(19).SetFocus: Exit Sub
     End If
     If TxtGridProduto(0) = "" Then TxtGridProduto(0).SetFocus: Exit Sub
     If MVal(TxtGridProduto(3)) = 0 Then TxtGridProduto(3).SetFocus: Exit Sub
     '****************************************************************************************************************************
     '********************************************* GRAVAR ***********************************************************************
     '****************************************************************************************************************************
     SQL = "DELETE VendaPedidoItemTmp " + Chr(13)
     SQL = SQL + "WHERE Produto = " + MSqlStr(TxtGridProduto(0))
     AbreTabela.SqlSELECT (SQL)
     If Index = 0 Then
         '************************************************************************************************************************
         '***************************************** DEVOLUCAO SUBST.TRIB. ********************************************************
         '************************************************************************************************************************
         If TxtFiscaisCalcular = "X" And TxtEmpresa <= "50" And TipoContabil = True Then
             If Mid(TxtCfop, 2) = "201" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949" Or Mid(TxtCfop, 2) = "411" Then
                 Iva_Pvv = UCase(Vinculo_PVV(TxtGridProduto(0), TxtDataPedido))
                 Iva = 0
                 Pvv = 0
                 If Iva_Pvv <> "" Then
                     If MLeft(Iva_Pvv, ":") = UCase("IVA") Then
                         Iva = MVal(MRight(Iva_Pvv, ":"))
                         '********************************************************************************************************
                         SQL = " SELECT * FROM (" + Chr(13)
                         SQL = SQL + "           SELECT Decreto,ROWNUM AS Ordem" + Chr(13)
                         SQL = SQL + "           FROM  CadProdutoDecreto" + Chr(13)
                         SQL = SQL + "           WHERE Codigo = " + MSqlStr(TxtGridProduto(0)) + Chr(13)
                         SQL = SQL + "           AND   Data  <= " + MSqlDat(TxtDataPedido) + Chr(13)
                         SQL = SQL + "           ORDER BY Data DESC" + Chr(13)
                         SQL = SQL + "          )"
                         SQL = SQL + " WHERE Ordem = 2"
                         Set TblConsDecr = AbreTabela.SqlSELECT(SQL)
                         If TblConsDecr.EOF Then
                             Ms = MCenterSt("Não Cadastrado o Decreto", 50) + Chr(13) + Chr(13)
                             Ms = Ms + MCenterSt("Anterior para o PRODUTO : " + TxtGridProduto(0), 50)
                             MsgBox UCase(Ms), vbCritical, "Atenção !!!"
                             VrGareTotal = 0
                             VrGnreTotal = 0
                             Set TblConsDecr = Nothing
                             Exit Sub
                         End If
                         '********************************************************************************************************
                         DecretoAnterior = TblConsDecr("Decreto")
                         Set TblConsDecr = Nothing
                         '********************************************************************************************************
                         ChaveDecreto = DecretoAnterior + "-" + Right(LblDestinatarioDescricao, 2) + "-" + TxtCfop
                         '********************************************************************************************************
                         SQL = " SELECT IcmsAliquota,IcmsBase AS Reducao" + Chr(13)
                         SQL = SQL + " FROM  LivDepartamento" + Chr(13)
                         SQL = SQL + " WHERE Chave = " + MSqlStr(ChaveDecreto)
                         Set TblConsDecr = AbreTabela.SqlSELECT(SQL)
                         If TblConsDecr.EOF Then
                             Ms = Ms + MCenterSt("Não Cadastrado", 50) + Chr(13) + Chr(13)
                             Ms = Ms + MCenterSt("CHAVE : " + ChaveDecreto, 50) + Chr(13)
                             Ms = Ms + MCenterSt("Decreto Anterior para o PRODUTO : " + TxtGridProduto(0), 50)
                             MsgBox UCase(Ms), vbCritical, "Atenção !!!"
                             VrGareTotal = 0
                             VrGnreTotal = 0
                             Set TblConsDecr = Nothing
                             Exit Sub
                         End If
                         AliquotaBase = TblConsDecr("IcmsAliquota")
                         ReducaoBase = TblConsDecr("Reducao")
                         Set TblConsDecr = Nothing
                         '********************************************************************************************************
                         ChaveDecreto = DecretoAnterior + "-SP-5202"
                         '********************************************************************************************************
                         SQL = " SELECT IcmsAliquota,IcmsBase AS Reducao" + Chr(13)
                         SQL = SQL + " FROM  LivDepartamento" + Chr(13)
                         SQL = SQL + " WHERE Chave = " + MSqlStr(ChaveDecreto)
                         Set TblConsDecr = AbreTabela.SqlSELECT(SQL)
                         If TblConsDecr.EOF Then
                             Ms = Ms + MCenterSt("Não Cadastrado", 50) + Chr(13) + Chr(13)
                             Ms = Ms + MCenterSt("CHAVE : " + ChaveDecreto, 50) + Chr(13)
                             Ms = Ms + MCenterSt("Decreto Anterior para o PRODUTO : " + TxtGridProduto(0), 50)
                             MsgBox UCase(Ms), vbCritical, "Atenção !!!"
                             VrGareTotal = 0
                             VrGnreTotal = 0
                             Set TblConsDecr = Nothing
                             Exit Sub
                         End If
                         Aliquota = TblConsDecr("IcmsAliquota")
                         Reducao = TblConsDecr("Reducao")
                         Set TblConsDecr = Nothing
                         '********************************************************************************************************
                         VrProduto = MVal(TxtGridProduto(5)) + (MVal(TxtGridProduto(10)) * MVal(TxtGridProduto(6)) / 100)
                         VrGnreImposto = (MVal(TxtGridProduto(5)) * AliquotaBase * ReducaoBase / 100 / 100)
                         BaseSt = VrProduto * (1 + Iva / 100)
                         If Reducao <> 66.67 Then
                            BaseSt = BaseSt * Reducao / 100
                         End If
                         If Right(LblEmpresaDescricao, 2) = Right(LblDestinatarioDescricao, 2) Then
                            If Reducao <> 66.67 Then
                               ValorST = (VrProduto * (1 + Iva / 100) * (Aliquota / 100 * Reducao / 100)) - VrGnreImposto
                            Else
                               ValorST = (VrProduto * (1 + Iva / 100) * (18 / 100)) - VrGnreImposto
                            End If
                         Else
                            ValorST = (VrProduto * (1 + Iva / 100) * (Aliquota / 100 * Reducao / 100)) - VrGnreImposto
                         End If
                         '********************************************************************************************************
                     Else
                         Pvv = MVal(MRight(Iva_Pvv, ":"))
                         '********************************************************************************************************
                         SQL = " SELECT * FROM (" + Chr(13)
                         SQL = SQL + "           SELECT Decreto,ROWNUM AS Ordem" + Chr(13)
                         SQL = SQL + "           FROM  CadProdutoDecreto" + Chr(13)
                         SQL = SQL + "           WHERE Codigo = " + MSqlStr(TxtGridProduto(0)) + Chr(13)
                         SQL = SQL + "           AND   Data  <= " + MSqlDat(TxtDataPedido) + Chr(13)
                         SQL = SQL + "           ORDER BY Data DESC" + Chr(13)
                         SQL = SQL + "          )"
                         SQL = SQL + " WHERE Ordem = 2"
                         Set TblConsDecr = AbreTabela.SqlSELECT(SQL)
                         If TblConsDecr.EOF Then
                             Ms = MCenterSt("Não Cadastrado o Decreto", 50) + Chr(13) + Chr(13)
                             Ms = Ms + MCenterSt("Anterior para o PRODUTO : " + TxtGridProduto(0), 50)
                             MsgBox UCase(Ms), vbCritical, "Atenção !!!"
                             VrGareTotal = 0
                             Set TblConsDecr = Nothing
                             Exit Sub
                         End If
                         '********************************************************************************************************
                         DecretoAnterior = TblConsDecr("Decreto")
                         Set TblConsDecr = Nothing
                         '********************************************************************************************************
                         ChaveDecreto = DecretoAnterior + "-" + Right(LblDestinatarioDescricao, 2) + "-" + TxtCfop
                         '********************************************************************************************************
                         SQL = " SELECT IcmsAliquota,IcmsBase AS Reducao" + Chr(13)
                         SQL = SQL + " FROM  LivDepartamento" + Chr(13)
                         SQL = SQL + " WHERE Chave = " + MSqlStr(ChaveDecreto)
                         Set TblConsDecr = AbreTabela.SqlSELECT(SQL)
                         If TblConsDecr.EOF Then
                             Ms = Ms + MCenterSt("Não Cadastrado", 50) + Chr(13) + Chr(13)
                             Ms = Ms + MCenterSt("CHAVE : " + ChaveDecreto, 50) + Chr(13)
                             Ms = Ms + MCenterSt("Decreto Anterior para o PRODUTO : " + TxtGridProduto(0), 50)
                             MsgBox UCase(Ms), vbCritical, "Atenção !!!"
                             VrGareTotal = 0
                             Set TblConsDecr = Nothing
                             Exit Sub
                         End If
                         AliquotaBase = TblConsDecr("IcmsAliquota")
                         ReducaoBase = TblConsDecr("Reducao")
                         Set TblConsDecr = Nothing
                         '********************************************************************************************************
                         ChaveDecreto = DecretoAnterior + "-SP-1102"
                         '********************************************************************************************************
                         SQL = " SELECT IcmsAliquota,IcmsBase AS Reducao" + Chr(13)
                         SQL = SQL + " FROM  LivDepartamento" + Chr(13)
                         SQL = SQL + " WHERE Chave = " + MSqlStr(ChaveDecreto)
                         Set TblConsDecr = AbreTabela.SqlSELECT(SQL)
                         If TblConsDecr.EOF Then
                             Ms = Ms + MCenterSt("Não Cadastrado", 50) + Chr(13) + Chr(13)
                             Ms = Ms + MCenterSt("CHAVE : " + ChaveDecreto, 50) + Chr(13)
                             Ms = Ms + MCenterSt("Decreto Anterior para o PRODUTO : " + TxtGridProduto(0), 50)
                             MsgBox UCase(Ms), vbCritical, "Atenção !!!"
                             VrGareTotal = 0
                             Set TblConsDecr = Nothing
                             Exit Sub
                         End If
                         Aliquota = TblConsDecr("IcmsAliquota")
                         Reducao = TblConsDecr("Reducao")
                         Set TblConsDecr = Nothing
                         '********************************************************************************************************
                         VrProduto = MVal(TxtGridProduto(5)) + MVal(TxtGridProduto(10)) * MVal(TxtGridProduto(6)) / 100
                         VrGnreImposto = (MVal(TxtGridProduto(5)) * AliquotaBase * ReducaoBase / 100 / 100)
                         BaseSt = MVal(TxtGridProduto(3)) * Pvv + MVal(TxtGridProduto(10)) * MVal(TxtGridProduto(6)) / 100
                         If Reducao <> 66.67 Then
                            BaseSt = BaseSt * Reducao / 100
                         End If
                         If Right(LblEmpresaDescricao, 2) = Right(LblDestinatarioDescricao, 2) Then
                            If Reducao <> 66.67 Then
                               ValorST = (BaseSt * (Aliquota / 100 * Reducao / 100)) - VrGnreImposto
                            Else
                               ValorST = (BaseSt * (18 / 100)) - VrGnreImposto
                            End If
                         Else
                            ValorST = (BaseSt * (Aliquota / 100 * Reducao / 100)) - VrGnreImposto
                         End If
                         '********************************************************************************************************
                     End If
                     BaseIcms = VrProduto * Reducao / 100
                     ValorIcms = (VrProduto * (Aliquota / 100 * Reducao / 100))
                     TxtGridProduto(16) = MFormat(BaseSt, "99999999#,##")
                     TxtGridProduto(17) = MFormat(ValorST, "99999999#,##")
                     TxtGridProduto(11) = MFormat(BaseIcms, "99999999#,##")
                 End If
             End If
         End If
         '************************************************************************************************************************
         SQL = "INSERT INTO VendaPedidoItemTmp (" + Chr(13)
         SQL = SQL + "Registro," + Chr(13)
         SQL = SQL + "Produto," + Chr(13)
         SQL = SQL + "Nome," + Chr(13)
         SQL = SQL + "Unidade," + Chr(13)
         SQL = SQL + "Quantidade," + Chr(13)
         SQL = SQL + "Unitario," + Chr(13)
         SQL = SQL + "Total," + Chr(13)
         SQL = SQL + "Ipi," + Chr(13)
         SQL = SQL + "Icms," + Chr(13)
         SQL = SQL + "SegFrete," + Chr(13)
         SQL = SQL + "Desconto," + Chr(13)
         SQL = SQL + "BaseIpi," + Chr(13)
         SQL = SQL + "BaseIcms," + Chr(13)
         SQL = SQL + "Reducao," + Chr(13)
         SQL = SQL + "Volume," + Chr(13)
         SQL = SQL + "Pedido," + Chr(13)
         SQL = SQL + "Custo," + Chr(13)
         SQL = SQL + "BaseST," + Chr(13)
         SQL = SQL + "ValorST," + Chr(13)
         SQL = SQL + "ValorIpi," + Chr(13)
         SQL = SQL + "CodOficial," + Chr(13)
         SQL = SQL + "Decreto)" + Chr(13)
         SQL = SQL + "Values (" + Chr(13)
         SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)                           'Registro
         SQL = SQL + MSqlStr(TxtGridProduto(0)) + "," + Chr(13)                     'Produto
         SQL = SQL + MSqlStr(TxtGridProduto(1)) + "," + Chr(13)                     'Nome
         SQL = SQL + MSqlStr(TxtGridProduto(2)) + "," + Chr(13)                     'Unidade
         SQL = SQL + MSqlNum(TxtGridProduto(3)) + "," + Chr(13)                     'Quantidade
         If MVal(TxtGridProduto(3)) <> 0 Then
             Unitario = MVal(TxtGridProduto(5)) / MVal(TxtGridProduto(3))
         Else
             Unitario = MVal(TxtGridProduto(4))
         End If
         SQL = SQL + MSqlNum(Unitario) + "," + Chr(13)                              'Unitario
         SQL = SQL + MSqlNum(TxtGridProduto(5)) + "," + Chr(13)                     'Total
         SQL = SQL + MSqlNum(TxtGridProduto(6)) + "," + Chr(13)                     'Ipi
         SQL = SQL + MSqlNum(TxtGridProduto(7)) + "," + Chr(13)                     'Icms
         SQL = SQL + MSqlNum(TxtGridProduto(8)) + "," + Chr(13)                     'Seg.Frete
         SQL = SQL + MSqlNum(TxtGridProduto(9)) + "," + Chr(13)                     'Desconto
         SQL = SQL + MSqlNum(TxtGridProduto(10)) + "," + Chr(13)                    'BaseIpi
         SQL = SQL + MSqlNum(TxtGridProduto(11)) + "," + Chr(13)                    'BaseIcms
         SQL = SQL + MSqlNum(TxtGridProduto(12)) + "," + Chr(13)                    'Reducao
         SQL = SQL + MSqlNum(TxtGridProduto(13)) + "," + Chr(13)                    'Volume
         SQL = SQL + MSqlNum(TxtGridProduto(14)) + "," + Chr(13)                    'Pedido
         SQL = SQL + MSqlNum(TxtGridProduto(15)) + "," + Chr(13)                    'Custo
         SQL = SQL + MSqlNum(TxtGridProduto(16)) + "," + Chr(13)                    'BaseST
         SQL = SQL + MSqlNum(TxtGridProduto(17)) + "," + Chr(13)                    'ValorST
         SQL = SQL + MSqlNum(TxtGridProduto(18)) + "," + Chr(13)                    'ValorIpi
         SQL = SQL + MSqlStr(TxtGridProduto(19)) + "," + Chr(13)                    'CodOficial
         DecretoCodigo = Vinculo_ProdutoDecreto(TxtGridProduto(0), TxtDataPedido)
        '********************************************************************************************************************
         If TipoOracle = "INDUSTRIA" Or TipoOracle = "TRANSFORMACAO" And InStr(LblDestinatarioDescricao, " P:F ") <> 0 Then
           DecretoCodigo = "0500"
         End If
         '********************************************************************************************************************
         SQL = SQL + MSqlStr(DecretoCodigo) + ")"                                   'Decreto
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         TxtContabilCalcular = "X"
         '************************************************************************************************************************
     End If
     DisplayProduto
     '****************************************************************************************************************************
     Calcular
     CalcularFiscais
     '****************************************************************************************************************************
     On Error Resume Next
    If (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And (Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949") Then
        TxtGridProduto(19).SetFocus
    Else
        TxtGridProduto(0).SetFocus
    End If
     TxtGridProduto(0).Locked = False
End Sub
Private Sub CmdRelac_Click()
    '****************************************************************************************************************************
    SQL = "SELECT Produto FROM " + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp " + Chr(13)
    SQL = SQL + " WHERE Quantidade > 0"
    SQL = SQL + " ORDER BY Produto "
    Set TblOrc = AbreTabela.SqlSELECT(SQL)
    Transfer = " IN("
    If Not (TblOrc.EOF) Then
        TblOrc.MoveFirst
        While Not (TblOrc.EOF)
            If Len(Transfer) > 5 Then Transfer = Transfer + ","
            Transfer = Transfer + MSqlStr(TblOrc("Produto"))
            TblOrc.MoveNext
        Wend
    End If
    Set TblOrc = Nothing
    Transfer = Transfer + ")"
    '****************************************************************************************************************************
    FrmVendaRelacDisp.Show
End Sub
Private Sub AjustarIcms()
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then Exit Sub
    '****************************************************************************************************************************
    '****************************************** FICHA DE SEPARAÇÃO **************************************************************
    '****************************************************************************************************************************
    If FlagVendaPedidoFicha = True Or Left(TxtRegistro, 2) >= "51" Then
        SQL = "UPDATE VendaPedidoItemTmp SET " + Chr(13)
        SQL = SQL + " Ipi = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " Icms = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " BaseIpi = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " BaseIcms = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " Reducao = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " BaseST = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " ValorIpi = " + MSqlNum(0)
        AbreTabela.SqlSELECT (SQL)
        Exit Sub
    End If
    '****************************************************************************************************************************
     Titulo = Me.Caption
     Me.Caption = "Ajustando Icms ..."
     Screen.MousePointer = vbHourglass
     If Opcao = "I" Then TxtFiscaisCalcular = "X"
     SQL = " SELECT " + Chr(13)
     SQL = SQL + " Produto,Quantidade,Total,BaseIpi,Ipi" + Chr(13)
     SQL = SQL + " FROM VendaPedidoItemTmp"
     Set TblConsPedItem = AbreTabela.SqlSELECT(SQL)
     While Not (TblConsPedItem.EOF)
         '************************************************************************************************************************
         '***************************************** DEVOLUCAO SUBST.TRIB. ********************************************************
         '************************************************************************************************************************
         If TxtFiscaisCalcular = "X" And TxtEmpresa <= "50" And TipoContabil = True Then
             TipoTrib = Right(Vinculo_ProdutoSTrib(TblConsPedItem("Produto"), TxtDataPedido, , , True), 2)
             If (TipoTrib = UCase("ST") Or TipoTrib = UCase("TS")) And (Mid(TxtCfop, 2) = "201" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949" Or Mid(TxtCfop, 2) = "411") Then
                 Iva_Pvv = UCase(Vinculo_PVV(TblConsPedItem("Produto"), TxtDataPedido))
                 Iva = 0
                 Pvv = 0
                 If Iva_Pvv <> "" Then
                     If MLeft(Iva_Pvv, ":") = UCase("IVA") Then
                         Iva = MVal(MRight(Iva_Pvv, ":"))
                         '********************************************************************************************************
                         SQL = " SELECT * FROM (" + Chr(13)
                         SQL = SQL + "           SELECT Decreto,ROWNUM AS Ordem" + Chr(13)
                         SQL = SQL + "           FROM  CadProdutoDecreto" + Chr(13)
                         SQL = SQL + "           WHERE Codigo = " + MSqlStr(TblConsPedItem("Produto")) + Chr(13)
                         SQL = SQL + "           AND   Data  <= " + MSqlDat(TxtDataPedido) + Chr(13)
                         SQL = SQL + "           ORDER BY Data DESC" + Chr(13)
                         SQL = SQL + "          )"
                         SQL = SQL + " WHERE Ordem = 2"
                         Set TblConsDecr = AbreTabela.SqlSELECT(SQL)
                         If TblConsDecr.EOF Then
                             Ms = MCenterSt("Não Cadastrado o Decreto", 50) + Chr(13) + Chr(13) + Chr(13)
                             Ms = Ms + MCenterSt("Anterior para o PRODUTO : " + TblConsPedItem("Produto"), 50) + Chr(13) + Chr(13)
                             Ms = Ms + MCenterSt("TIPO TRIBUTAÇÃO : " + TipoTrib, 50)
                             MsgBox UCase(Ms), vbCritical, "Atenção !!!"
                             VrGareTotal = 0
                             VrGnreTotal = 0
                             Set TblConsDecr = Nothing
                             Screen.MousePointer = 0: Exit Sub
                         End If
                         '********************************************************************************************************
                         DecretoAnterior = TblConsDecr("Decreto")
                         Set TblConsDecr = Nothing
                         '********************************************************************************************************
                         ChaveDecreto = DecretoAnterior + "-" + Right(LblDestinatarioDescricao, 2) + "-" + TxtCfop
                         '********************************************************************************************************
                         SQL = " SELECT IcmsAliquota,IcmsBase AS Reducao" + Chr(13)
                         SQL = SQL + " FROM  LivDepartamento" + Chr(13)
                         SQL = SQL + " WHERE Chave = " + MSqlStr(ChaveDecreto)
                         Set TblConsDecr = AbreTabela.SqlSELECT(SQL)
                         If TblConsDecr.EOF Then
                             Ms = Ms + MCenterSt("Não Cadastrado", 50) + Chr(13) + Chr(13)
                             Ms = Ms + MCenterSt("CHAVE : " + ChaveDecreto, 50) + Chr(13)
                             Ms = Ms + MCenterSt("Decreto Anterior para o PRODUTO : " + TblConsPedItem("Produto"), 50)
                             MsgBox UCase(Ms), vbCritical, "Atenção !!!"
                             VrGareTotal = 0
                             VrGnreTotal = 0
                             Set TblConsDecr = Nothing
                             Screen.MousePointer = 0: Exit Sub
                         End If
                         AliquotaBase = TblConsDecr("IcmsAliquota")
                         ReducaoBase = TblConsDecr("Reducao")
                         Set TblConsDecr = Nothing
                         '********************************************************************************************************
                         ChaveDecreto = DecretoAnterior + "-SP-5202"
                         '********************************************************************************************************
                         SQL = " SELECT IcmsAliquota,IcmsBase AS Reducao" + Chr(13)
                         SQL = SQL + " FROM  LivDepartamento" + Chr(13)
                         SQL = SQL + " WHERE Chave = " + MSqlStr(ChaveDecreto)
                         Set TblConsDecr = AbreTabela.SqlSELECT(SQL)
                         If TblConsDecr.EOF Then
                             Ms = Ms + MCenterSt("Não Cadastrado", 50) + Chr(13) + Chr(13)
                             Ms = Ms + MCenterSt("CHAVE : " + ChaveDecreto, 50) + Chr(13)
                             Ms = Ms + MCenterSt("Decreto Anterior para o PRODUTO : " + TblConsPedItem("Produto"), 50)
                             MsgBox UCase(Ms), vbCritical, "Atenção !!!"
                             VrGareTotal = 0
                             VrGnreTotal = 0
                             Set TblConsDecr = Nothing
                             Screen.MousePointer = 0: Exit Sub
                         End If
                         Aliquota = TblConsDecr("IcmsAliquota")
                         Reducao = TblConsDecr("Reducao")
                         Set TblConsDecr = Nothing
                         '********************************************************************************************************
                         VrProduto = MVal(TblConsPedItem("Total")) + (MVal(TblConsPedItem("BaseIpi")) * MVal(TblConsPedItem("Ipi")) / 100)
                         VrGnreImposto = (MVal(TblConsPedItem("Total")) * AliquotaBase * ReducaoBase / 100 / 100)
                         BaseSt = VrProduto * (1 + Iva / 100)
                         If Reducao <> 66.67 Then
                            BaseSt = BaseSt * Reducao / 100
                         End If
                         If Right(LblEmpresaDescricao, 2) = Right(LblDestinatarioDescricao, 2) Then
                            If Reducao <> 66.67 Then
                               ValorST = (VrProduto * (1 + Iva / 100) * (Aliquota / 100 * Reducao / 100)) - VrGnreImposto
                            Else
                               ValorST = (VrProduto * (1 + Iva / 100) * (18 / 100)) - VrGnreImposto
                            End If
                         Else
                            ValorST = (VrProduto * (1 + Iva / 100) * (Aliquota / 100 * Reducao / 100)) - VrGnreImposto
                         End If
                         '********************************************************************************************************
                     Else
                         Pvv = MVal(MRight(Iva_Pvv, ":"))
                         '********************************************************************************************************
                         SQL = " SELECT * FROM (" + Chr(13)
                         SQL = SQL + "           SELECT Decreto,ROWNUM AS Ordem" + Chr(13)
                         SQL = SQL + "           FROM  CadProdutoDecreto" + Chr(13)
                         SQL = SQL + "           WHERE Codigo = " + MSqlStr(TblConsPedItem("Produto")) + Chr(13)
                         SQL = SQL + "           AND   Data  <= " + MSqlDat(TxtDataPedido) + Chr(13)
                         SQL = SQL + "           ORDER BY Data DESC" + Chr(13)
                         SQL = SQL + "          )"
                         SQL = SQL + " WHERE Ordem = 2"
                         Set TblConsDecr = AbreTabela.SqlSELECT(SQL)
                         If TblConsDecr.EOF Then
                             Ms = MCenterSt("Não Cadastrado o Decreto", 50) + Chr(13) + Chr(13)
                             Ms = Ms + MCenterSt("Anterior para o PRODUTO : " + TblConsPedItem("Produto"), 50)
                             MsgBox UCase(Ms), vbCritical, "Atenção !!!"
                             VrGareTotal = 0
                             Set TblConsDecr = Nothing
                             Screen.MousePointer = 0: Exit Sub
                         End If
                         '********************************************************************************************************
                         DecretoAnterior = TblConsDecr("Decreto")
                         Set TblConsDecr = Nothing
                         '********************************************************************************************************
                         ChaveDecreto = DecretoAnterior + "-" + Right(LblDestinatarioDescricao, 2) + "-" + TxtCfop
                         '********************************************************************************************************
                         SQL = " SELECT IcmsAliquota,IcmsBase AS Reducao" + Chr(13)
                         SQL = SQL + " FROM  LivDepartamento" + Chr(13)
                         SQL = SQL + " WHERE Chave = " + MSqlStr(ChaveDecreto)
                         Set TblConsDecr = AbreTabela.SqlSELECT(SQL)
                         If TblConsDecr.EOF Then
                             Ms = Ms + MCenterSt("Não Cadastrado", 50) + Chr(13) + Chr(13)
                             Ms = Ms + MCenterSt("CHAVE : " + ChaveDecreto, 50) + Chr(13)
                             Ms = Ms + MCenterSt("Decreto Anterior para o PRODUTO : " + TblConsPedItem("Produto"), 50)
                             MsgBox UCase(Ms), vbCritical, "Atenção !!!"
                             VrGareTotal = 0
                             Set TblConsDecr = Nothing
                             Screen.MousePointer = 0: Exit Sub
                         End If
                         AliquotaBase = TblConsDecr("IcmsAliquota")
                         ReducaoBase = TblConsDecr("Reducao")
                         Set TblConsDecr = Nothing
                         '********************************************************************************************************
                         ChaveDecreto = DecretoAnterior + "-SP-1102"
                         '********************************************************************************************************
                         SQL = " SELECT IcmsAliquota,IcmsBase AS Reducao" + Chr(13)
                         SQL = SQL + " FROM  LivDepartamento" + Chr(13)
                         SQL = SQL + " WHERE Chave = " + MSqlStr(ChaveDecreto)
                         Set TblConsDecr = AbreTabela.SqlSELECT(SQL)
                         If TblConsDecr.EOF Then
                             Ms = Ms + MCenterSt("Não Cadastrado", 50) + Chr(13) + Chr(13)
                             Ms = Ms + MCenterSt("CHAVE : " + ChaveDecreto, 50) + Chr(13)
                             Ms = Ms + MCenterSt("Decreto Anterior para o PRODUTO : " + TblConsPedItem("Produto"), 50)
                             MsgBox UCase(Ms), vbCritical, "Atenção !!!"
                             VrGareTotal = 0
                             Set TblConsDecr = Nothing
                             Screen.MousePointer = 0: Exit Sub
                         End If
                         Aliquota = TblConsDecr("IcmsAliquota")
                         Reducao = TblConsDecr("Reducao")
                         Set TblConsDecr = Nothing
                         '********************************************************************************************************
                         VrProduto = MVal(TblConsPedItem("Total")) + MVal(TblConsPedItem("BaseIpi")) * MVal(TblConsPedItem("Ipi")) / 100
                         VrGnreImposto = (MVal(TblConsPedItem("Total")) * AliquotaBase * ReducaoBase / 100 / 100)
                         BaseSt = TblConsPedItem("Quantidade") * Pvv + MVal(TblConsPedItem("BaseIpi")) * MVal(TblConsPedItem("Ipi")) / 100
                         If Reducao <> 66.67 Then
                            BaseSt = BaseSt * Reducao / 100
                         End If
                         If Right(LblEmpresaDescricao, 2) = Right(LblDestinatarioDescricao, 2) Then
                            If Reducao <> 66.67 Then
                               ValorST = (BaseSt * (Aliquota / 100 * Reducao / 100)) - VrGnreImposto
                            Else
                               ValorST = (BaseSt * (18 / 100)) - VrGnreImposto
                            End If
                         Else
                            ValorST = (BaseSt * (Aliquota / 100 * Reducao / 100)) - VrGnreImposto
                         End If
                         '********************************************************************************************************
                     End If
                     SQL = "UPDATE VendaPedidoItemTmp SET " + Chr(13)
                     SQL = SQL + " BaseSt = " + MSqlNum(BaseSt) + "," + Chr(13)
                     SQL = SQL + " ValorSt = " + MSqlNum(ValorST) + Chr(13)
                     SQL = SQL + " WHERE  Produto =  " + MSqlStr(TblConsPedItem("Produto"))
                     AbreTabela.SqlSELECT (SQL)
                 End If
             End If
             '********************************************************************************************************************
             SQL = " SELECT VendaME, Decreto, Situacao, SituacaoFE FROM CadProduto WHERE Codigo = " + MSqlStr(TblConsPedItem("Produto"))
             Set TblConsPro = AbreTabela.SqlSELECT(SQL)
             VendaMe = MNull(TblConsPro("VendaME"))
             Decreto = TblConsPro("Decreto")
             '********************************************************************************************************************
             If TipoOracle = "INDUSTRIA" And InStr(LblDestinatarioDescricao, " P:F ") <> 0 Then
                Decreto = "0500"
             End If
             '********************************************************************************************************************
             Situacao = TblConsPro("Situacao")
             Set TblConsPro = Nothing
             ChaveDecreto = Decreto + "-" + Right(LblDestinatarioDescricao, 2) + "-" + TxtCfop
             If Situacao = "060" Then
                 SQL = "SELECT CfopSt FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
                 Set TblConsSt = AbreTabela.SqlSELECT(SQL)
                 CfopSt = TblConsSt("CfopSt")
                 Set TblConsSt = Nothing
             End If
             If (Left(TxtCfop, 1) = "1" Or Left(TxtCfop, 1) = "5") And Situacao = "060" Then
                 ChaveDecreto = Decreto + "-" + Right(LblDestinatarioDescricao, 2) + "-" + Left(TxtCfop, 1) + CStr(CfopSt)
             End If
             SQL = " SELECT * FROM LivDepartamento "
             SQL = SQL + " WHERE "
             SQL = SQL + " Chave = " + MSqlStr(ChaveDecreto)
             Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
             If Not (TblConsDecreto.EOF) Then
                 SQL = "UPDATE VendaPedidoItemTmp SET "
                 If (MicroEmpresa = True Or FisJur = True) And VendaMe = "X" And TxtEntSai = "S" Then
                     UfDes = Right(LblDestinatarioDescricao, 2)
                     Aliquota = 7: If UfDes = "SP" Then Aliquota = 18
                     If UfDes = "ES" Or UfDes = "MG" Or UfDes = "RJ" Or UfDes = "PR" Or UfDes = "RS" Or UfDes = "SC" Then Aliquota = 12
                     '************************************************************************************************************
                     If Not ((Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949")) Then
                         If AliquotaPadrao <> 0 And Aliquota <> 0 Then Aliquota = AliquotaPadrao                      ' EMPRESA SAÍDA - EPP MICROEMPRESA
                     End If
                     '************************************************************************************************************
                     SQL = SQL + " Icms = " + MSqlNum(Aliquota) + ","
                     SQL = SQL + " BaseIcms = Total - Desconto ,"
                     SQL = SQL + " Reducao = " + MSqlStr("0")
                 Else
                     Aliquota = TblConsDecreto("IcmsAliquota")
                     '************************************************************************************************************
                     If Not ((Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949")) Then
                         If AliquotaPadrao <> 0 And Aliquota <> 0 Then Aliquota = AliquotaPadrao                     ' EMPRESA SAÍDA - EPP MICROEMPRESA
                     End If
                     '************************************************************************************************************
                     SQL = SQL + " Reducao = " + MSqlNum(100 - MVal(TblConsDecreto("IcmsBase")))
                 End If
                 SQL = SQL + " WHERE "
                 SQL = SQL + " Produto =  " + MSqlStr(TblConsPedItem("Produto"))
                 AbreTabela.SqlSELECT (SQL)
                 '****************************************************************************************************************
                ' ATENCAO PARA VAREJO NÃO CALCULAR IPI
                '****************************************************************************************************************
                 If TipoOracle = "INDUSTRIA" Then
                     SQL = "UPDATE VendaPedidoItemTmp SET "
                     SQL = SQL + " BaseIpi = TRUNC((Total - Desconto) * " + MSqlNum(TblConsDecreto("IpiBase")) + " +.5 ) / 100 "
                     SQL = SQL + " WHERE  Produto =  " + MSqlStr(TblConsPedItem("Produto"))
                     AbreTabela.SqlSELECT (SQL)
                 End If
                 '****************************************************************************************************************
             End If
         End If
         TblConsPedItem.MoveNext
     Wend
     DoEvents
     Set TblConsPedItem = Nothing
     '****************************************************************************************************************************
     Me.Caption = Titulo
     Screen.MousePointer = 0
End Sub
Private Sub DisplayProduto()
    '****************************************************************************************************************************
    If GeradoDireto = True Then Exit Sub
    '**************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        SQL = "SELECT COUNT(*) FROM VendaPedidoItemTmp"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) <> 0 Then
           TxtContabilCalcular = "X"
        End If
        Set TblCons = Nothing
    End If
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Produto AS " + DBGridProduto.Columns(0).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Decreto||'-'||VendaPedidoItemTmp.Nome AS " + DBGridProduto.Columns(1).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Unidade AS " + DBGridProduto.Columns(2).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Quantidade AS " + DBGridProduto.Columns(3).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Unitario AS " + DBGridProduto.Columns(4).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Total AS " + DBGridProduto.Columns(5).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Ipi AS " + DBGridProduto.Columns(6).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Icms AS " + DBGridProduto.Columns(7).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.SegFrete AS " + DBGridProduto.Columns(8).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Desconto AS " + DBGridProduto.Columns(9).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.BaseIpi AS " + DBGridProduto.Columns(10).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.BaseIcms AS " + DBGridProduto.Columns(11).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Reducao AS " + DBGridProduto.Columns(12).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Volume AS " + DBGridProduto.Columns(13).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Pedido AS " + DBGridProduto.Columns(14).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Custo AS " + DBGridProduto.Columns(15).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.BaseST AS " + DBGridProduto.Columns(16).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.ValorST AS " + DBGridProduto.Columns(17).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.ValorIpi AS " + DBGridProduto.Columns(18).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.CodOficial AS " + DBGridProduto.Columns(19).DataField + " ," + Chr(13)
    SQL = SQL + " CadProduto.Nome " + DBGridProduto.Columns(20).DataField + "  " + Chr(13)
    SQL = SQL + " FROM  VendaPedidoItemTmp,CadProduto"
    SQL = SQL + " WHERE VendaPedidoItemTmp.CodOficial = CadProduto.Codigo"
    SQL = SQL + " ORDER BY VendaPedidoItemTmp.Produto "
  '****************************************************************************************************************************
    On Error Resume Next
    TblGridVendaPedidoItem.Close
    TblGridVendaPedidoItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridProduto.DataSource = TblGridVendaPedidoItem
    If Not (TblGridVendaPedidoItem.EOF) Then TblGridVendaPedidoItem.MoveLast
    On Error GoTo 0
    '****************************************************************************************************************************
    For A = 0 To 20
        TxtGridProduto(A) = ""
    Next A
    DisplayComissao
End Sub
Private Sub DBGridProduto_Click()
    If (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And (Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949") Then
        ScrollProduto.Value = 60
    End If
End Sub
Private Sub DBGridproduto_SelChange(Cancel As Integer)
    For A = 0 To 20
        If A = 1 Then
            TxtGridProduto(A) = Mid(DBGridProduto.Columns(A), 6)
        Else
            TxtGridProduto(A) = DBGridProduto.Columns(A)
        End If
        MascTip = ""
        If A = 0 Then MascTip = "#####-#"              'Produto
        If A = 3 Then MascTip = "999999#,###"          'Quantidade
        If A = 4 Then MascTip = "999999#,####"         'Unitario
        If A = 5 Then MascTip = "99999999#,##"         'Total
        If A = 6 Then MascTip = "99#,##"               'Ipi
        If A = 7 Then MascTip = "99#,##"               'Icms
        If A = 8 Then MascTip = "99999999#,##"         'SegFrete
        If A = 9 Then MascTip = "99999999#,##"         'Desconto
        If A = 10 Then MascTip = "99999999#,##"        'BaseIpi
        If A = 11 Then MascTip = "99999999#,##"        'BaseIcms
        If A = 12 Then MascTip = "99#,####"            'Reducao
        If A = 13 Then MascTip = "999999#"             'Volume
        If A = 14 Then MascTip = "999999#,###"         'Pedido
        If A = 15 Then MascTip = "999999#,####"        'Custo
        If A = 16 Then MascTip = "99999999#,##"        'BaseST
        If A = 17 Then MascTip = "99999999#,##"        'ValorST
        If A = 18 Then MascTip = "99999999#,##"        'ValorIpi
        If MascTip <> "" Then
            TxtGridProduto(A) = MFormat(TxtGridProduto(A), MascTip)
        End If
    Next A
    TxtGridProduto(0).SetFocus
End Sub
Private Sub CmdProdutoFirst_Click()
    If Not (TblGridVendaPedidoItem.EOF) Then TblGridVendaPedidoItem.MoveFirst
    CmdProdutoFirst.SetFocus
End Sub
Private Sub CmdProdutoPrevious_Click()
    On Error Resume Next
    If Not TblGridVendaPedidoItem.BOF Then TblGridVendaPedidoItem.MovePrevious
    If DBGridProduto.Row < 0 Then TblGridVendaPedidoItem.MoveFirst
    CmdProdutoPrevious.SetFocus
End Sub
Private Sub CmdProdutoNext_Click()
    If Not TblGridVendaPedidoItem.EOF Then TblGridVendaPedidoItem.MoveNext
    If DBGridProduto.Row < 0 Then TblGridVendaPedidoItem.MoveLast
    CmdProdutoNext.SetFocus
End Sub
Private Sub CmdProdutoLast_Click()
    If Not (TblGridVendaPedidoItem.EOF) Then TblGridVendaPedidoItem.MoveLast
    CmdProdutoLast.SetFocus
End Sub
Private Sub TxtGridProduto_GotFocus(Index As Integer)
    If TxtEntSai = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Tipo de Entrada ou Saida", vbExclamation, "Atenção ! ! !": TxtEntSai.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtEmpresa = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Empresa", vbExclamation, "Atenção ! ! !": TxtEmpresa.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtDestinatario = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Destinatario", vbExclamation, "Atenção ! ! !": TxtDestinatario.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtTipoMovimento = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Tipo de Movimento", vbExclamation, "Atenção ! ! !": TxtTipoMovimento.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtCfop = "" Then TabNavegacao.Tab = 0: MsgBox "Informe CFOP", vbExclamation, "Atenção ! ! !": TxtCfop.SetFocus: Screen.MousePointer = 0: Exit Sub
    
    If Index = 0 And MVal(TxtGridProduto(Index)) = 0 Then
       TxtGridProduto(Index).Locked = False
    End If

    If Index = 0 Or Index = 19 Then MensStatusBar "[F1]-Grid"
    Scroll = 0
    For A = 0 To Index
        Scroll = Scroll + TxtGridProduto(A).Width
    Next A
    Scroll = Scroll - 8000
    If Scroll < 120 Then Scroll = 120
    ScrollProduto.Value = Scroll
    FraProdutoNavega.Left = -ScrollProduto.Value + 60
    If Index = 4 Then
        UnitarioOld = MVal(TxtGridProduto(Index))
    End If
    
    If Index = 0 Then
        TxtGridProduto(0) = PFormat(TxtGridProduto(0), "#####-#")
        If TxtGridProduto(0) = "00000-0" Then
            TxtGridProduto(0) = ""
            TxtGridProduto(1) = ""
            TxtGridProduto(2) = ""
        End If
    End If

    If Index = 19 Then
        Scroll = 21300
        ScrollProduto.Value = Scroll
        FraProdutoNavega.Left = -ScrollProduto.Value
    End If
    
    TxtGridProduto(Index).SelStart = 0
    TxtGridProduto(Index).SelLength = Len(TxtGridProduto(Index))
    TxtGridProduto(Index).BackColor = &H80000016
 
End Sub
Private Sub TxtGridProduto_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Or Index = 19 Then
        If Index = 0 And TxtGridProduto(0).Locked = True Then Exit Sub
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridProduto(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridProduto(Index)
            Transfer = "Produto"
            FrmGridCadProduto.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridProduto_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 13 Then
           TxtGridProduto(16).SetFocus
           Exit Sub
        End If
        If Index = 18 Then
            CmdProduto(0).SetFocus
            Exit Sub
        End If
        If Index = 19 Then
            TxtGridProduto(0).SetFocus
            FraProdutoNavega.Left = 60
            FraProdutoDados.Left = 120
            TxtGridProduto(0).SelStart = 0
            TxtGridProduto(0).SelLength = Len(TxtGridProduto(0))
            TxtGridProduto(0).BackColor = &H80000016
            Exit Sub
        End If
        If Index = 0 And TxtGridProduto(0) <> "" Then
            TxtGridProduto(0) = PFormat(TxtGridProduto(0), "#####-#")
            If MVal(TxtGridProduto(0)) = 0 Then
                TxtGridProduto(0) = ""
                For A = 0 To 20
                    TxtGridProduto(A) = ""
                Next A
                CmdProduto(0).SetFocus
                Exit Sub
            End If
            SQL = " SELECT Codigo FROM CadProduto " + Chr(13)
            SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtGridProduto(0)) + Chr(13)
            SQL = SQL + " AND Codigo NOT IN (SELECT Produto FROM CadServico)"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If (TblCons.EOF) Then
                MsgBox "Produto Não Cadastrado ou é Serviço", vbExclamation, "Atenção ! ! !"
                Set TblCons = Nothing
                For A = 0 To 20: TxtGridProduto(A) = "": Next A
                    TxtGridProduto(0).SetFocus
                    Exit Sub
                End If
                Set TblCons = Nothing
            End If
            If Index = 0 And TxtGridProduto(0) = "" Then
                Calcular
                TabNavegacao.Tab = 2
                If FraParcela.Visible = True Then
                    On Error Resume Next
                    CmdParcela(0).SetFocus
                    On Error GoTo 0
                Else
                    TxtFormaPgto.SetFocus
                End If
                Exit Sub
            Else
                Sendkeys "{TAB}"
                Exit Sub
            End If
        End If
        If Index = 0 Then
            If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
        End If
        If Index = 11 Then
        
        End If
End Sub
Private Sub TxtGridProduto_LostFocus(Index As Integer)
    If FocoPoint = True Then Exit Sub
    TxtGridProduto(Index).BackColor = &H80000018
    MensStatusBar ""
    '****************************************************************************************************************************
    If Index = 0 Then
    '************************************************************************************************************************
       If TxtGridProduto(0) = "" Then
           For A = 0 To 20
               TxtGridProduto(A) = ""
           Next A
           Exit Sub
       End If
       If (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And (Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949") Then
          If MVal(TxtGridProduto(19)) = 0 Then
                MsgBox "Obrigatório informar o Código Oficial do Produto", vbCritical, "Atenção ! ! !"
                Scroll = 21300
                ScrollProduto.Value = Scroll
                FraProdutoNavega.Left = -ScrollProduto.Value
                TxtGridProduto(19).SetFocus
                Exit Sub
          End If
        End If
    End If
    '****************************************************************************************************************************
    If Index = 19 Then
        '************************************************************************************************************************
        If TxtGridProduto(19) = "" Then
            For A = 0 To 20
                TxtGridProduto(A) = ""
            Next A
            Exit Sub
        End If
        '************************************************************************************************************************
        If MVal(TxtGridProduto(19)) = 0 Then
           MascTip = "#####-#": MascCpo = TxtGridProduto(19): Mascara: TxtGridProduto(19) = MascRet
           TxtGridProduto(19).SetFocus
           Exit Sub
        End If
        '************************************************************************************************************************
        MascTip = "#####-#": MascCpo = TxtGridProduto(19): Mascara: TxtGridProduto(19) = MascRet
        If Not (TxtGridProduto(0) = "" And TxtGridProduto(1) = "" And TxtGridProduto(19) <> "") Then
            If TxtGridProduto(0) = "" Then
                For A = 0 To 20
                    TxtGridProduto(A) = ""
                Next A
                Exit Sub
            End If
        Else
            '*********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.Produto AS " + DBGridProduto.Columns(0).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.Nome AS " + DBGridProduto.Columns(1).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.Unidade AS " + DBGridProduto.Columns(2).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.Quantidade AS " + DBGridProduto.Columns(3).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.Unitario AS " + DBGridProduto.Columns(4).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.Total AS " + DBGridProduto.Columns(5).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.Ipi AS " + DBGridProduto.Columns(6).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.Icms AS " + DBGridProduto.Columns(7).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.SegFrete AS " + DBGridProduto.Columns(8).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.Desconto AS " + DBGridProduto.Columns(9).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.BaseIpi AS " + DBGridProduto.Columns(10).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.BaseIcms AS " + DBGridProduto.Columns(11).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.Reducao AS " + DBGridProduto.Columns(12).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.Volume AS " + DBGridProduto.Columns(13).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.Pedido AS " + DBGridProduto.Columns(14).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.Custo AS " + DBGridProduto.Columns(15).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.BaseST AS " + DBGridProduto.Columns(16).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.ValorST AS " + DBGridProduto.Columns(17).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.ValorIpi AS " + DBGridProduto.Columns(18).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoItemTmp.CodOficial AS " + DBGridProduto.Columns(19).DataField + " ," + Chr(13)
            SQL = SQL + " CadProduto.Nome " + DBGridProduto.Columns(20).DataField + "  " + Chr(13)
            SQL = SQL + " FROM  VendaPedidoItemTmp,CadProduto" + Chr(13)
            SQL = SQL + " WHERE VendaPedidoItemTmp.CodOficial = CadProduto.Codigo" + Chr(13)
            SQL = SQL + " AND   VendaPedidoItemTmp.Produto = " + MSqlStr(TxtGridProduto(Index))
            Set TblConsoK = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsoK.EOF) Then
                For A = 0 To 20
                    If Not (IsNull(TblConsoK(A))) Then
                        TxtGridProduto(A) = TblConsoK(A)
                    Else
                        TxtGridProduto(A) = ""
                    End If
                Next A
                Set TblConsoK = Nothing
                TxtGridProduto(0).Locked = True
                Exit Sub
            End If
            Set TblConsoK = Nothing
            '*********************************************************************************************************************
            SQL = "SELECT Nome,NaoComercializavel FROM CadProduto WHERE Codigo = " + MSqlStr(TxtGridProduto(Index))
            Set TblConsComer = AbreTabela.SqlSELECT(SQL)
            If TblConsComer.EOF Then
                MsgBox "Não Cadastrado", vbCritical, "Atenção ! ! !"
                TxtGridProduto(19) = ""
                TxtGridProduto(20) = ""
                TxtGridProduto(19).SetFocus
                TxtGridProduto(0).Locked = False
                Exit Sub
            Else
                TxtGridProduto(20) = TblConsComer("Nome")
                If IsNull(TblConsComer("NaoComercializavel")) Then
                    TxtGridProduto(0) = TxtGridProduto(19)
                    TxtGridProduto(1) = TxtGridProduto(20)
                    TabNavegacao.Tab = 1: TxtGridProduto(0).SetFocus
                    FraProdutoNavega.Left = 60
                    FraProdutoDados.Left = 120
                    TxtGridProduto(0).SelStart = 0
                    TxtGridProduto(0).SelLength = Len(TxtGridProduto(0))
                    TxtGridProduto(0).BackColor = &H80000016
                    TxtGridProduto(0).Locked = True
                    Exit Sub
                End If
            End If
            Set TblConsComer = Nothing
        End If
    End If
    '****************************************************************************************************************************
    If Index = 1 Then
       If MVal(TxtGridProduto(0)) <> 0 And TxtGridProduto(0) <> TxtGridProduto(19) Then
            SQL = "SELECT Nome FROM CadProduto WHERE Codigo = " + MSqlStr(TxtGridProduto(0))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TxtGridProduto(1) = TblCons("Nome") Then
               MsgBox "OBRIGATÓRIO MUDAR A DESCRIÇÃO PARA ESTE PRODUTO NÃO COMERCIALIZAVEL", vbExclamation, "Atenção ! ! !"
               Set TblCons = Nothing
               TxtGridProduto(1).SetFocus
               Exit Sub
            End If
            Set TblCons = Nothing
       End If
    End If
    '****************************************************************************************************************************
    TxtGridProduto(0) = PFormat(TxtGridProduto(0), "#####-#")
    If TxtGridProduto(0) = "00000-0" Then
        TxtGridProduto(1) = ""
        TxtGridProduto(2) = ""
        Exit Sub
    End If
    If Index = 0 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.Produto AS " + DBGridProduto.Columns(0).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.Nome AS " + DBGridProduto.Columns(1).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.Unidade AS " + DBGridProduto.Columns(2).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.Quantidade AS " + DBGridProduto.Columns(3).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.Unitario AS " + DBGridProduto.Columns(4).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.Total AS " + DBGridProduto.Columns(5).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.Ipi AS " + DBGridProduto.Columns(6).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.Icms AS " + DBGridProduto.Columns(7).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.SegFrete AS " + DBGridProduto.Columns(8).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.Desconto AS " + DBGridProduto.Columns(9).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.BaseIpi AS " + DBGridProduto.Columns(10).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.BaseIcms AS " + DBGridProduto.Columns(11).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.Reducao AS " + DBGridProduto.Columns(12).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.Volume AS " + DBGridProduto.Columns(13).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.Pedido AS " + DBGridProduto.Columns(14).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.Custo AS " + DBGridProduto.Columns(15).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.BaseST AS " + DBGridProduto.Columns(16).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.ValorST AS " + DBGridProduto.Columns(17).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.ValorIpi AS " + DBGridProduto.Columns(18).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoItemTmp.CodOficial AS " + DBGridProduto.Columns(19).DataField + " ," + Chr(13)
        SQL = SQL + " CadProduto.Nome " + DBGridProduto.Columns(20).DataField + "  " + Chr(13)
        SQL = SQL + " FROM  VendaPedidoItemTmp,CadProduto"
        SQL = SQL + " WHERE VendaPedidoItemTmp.CodOficial = CadProduto.Codigo"
        SQL = SQL + " AND   VendaPedidoItemTmp.Produto = " + MSqlStr(TxtGridProduto(0))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            For A = 0 To 20
                If Not (IsNull(TblCons(A))) Then
                    TxtGridProduto(A) = TblCons(A)
                Else
                    TxtGridProduto(A) = ""
                End If
            Next A
        End If
        Set TblCons = Nothing
        If Opcao = "I" Then
            For A = 4 To 18
                TxtGridProduto(A) = ""
            Next A
        End If
        '***********************************************************************************************************************
        If Ms_EstoqueOnLineOk = False Then
           TxtGridProduto(3).ToolTipText = ""
        Else
           Ms_EstoqueOnLine = MEstoqueOnLine(TxtGridProduto(0), "P" + TxtRegistro, True, True, True)
           TxtGridProduto(3).ToolTipText = Ms_EstoqueOnLine
        End If
        '***********************************************************************************************************************
    End If
    If Len(TxtGridProduto(0)) <> 0 Then
        If Len(TxtGridProduto(0)) = 8 Then
            SQL = "SELECT Codigo FROM CadProduto WHERE Classificacao = " + MSqlStr(TxtGridProduto(0)) + " OR ClassificacaoOld = " + MSqlStr(TxtGridProduto(0))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            TxtGridProduto(0) = TblCons("Codigo")
            Set TblCons = Nothing
        End If
        If TipoOracle = "VAREJO" Then  ' Or TipoOracle = "TRANSFORMACAO"' Then
            SQL = "SELECT Codigo,Nome,NaoComercializavel,CustoDevolucao,CustoTransferencia,VendaME,Situacao,ConversorUnidade AS Unidade,Unidade AS UnidadePadrao,Decreto,CustoFinal,Tabela,Reposicao,DescontoNf,DescontoMercadoria,FreteValor FROM CadProduto WHERE Codigo= " + MSqlStr(TxtGridProduto(0))
        Else
            SQL = "SELECT Codigo,Nome,NaoComercializavel,VendaME,Situacao,Unidade AS Unidade,Unidade AS UnidadePadrao,Decreto,CustoFinal,Tabela FROM CadProduto WHERE Codigo= " + MSqlStr(TxtGridProduto(0))
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '***************************************************************************************************************************
        VendaMe = MStr(TblCons("VendaME"))
        If Not (IsNull(TblCons("NaoComercializavel"))) Then
            Ms = "   PRODUTO NÃO COMERCIALIZAVEL" + Chr(13) + Chr(13)
            Ms = Ms + "OBRIGATORIO ESCOLHER UM SIMILAR"
            MsgBox Ms, vbExclamation, "Atenção ! ! !"
            TxtGridProduto(0) = ""
            TxtGridProduto(1) = ""
            TabNavegacao.Tab = 1: TxtGridProduto(0).SetFocus
            Exit Sub
        End If
        '***************************************************************************************************************************
        UnidadeProduto = TblCons("Unidade")
        '***************************************************************************************************************************
        If TxtGridProduto(0) <> TblCons("Codigo") Or TxtGridProduto(0) = "" Then TxtGridProduto(0) = TblCons("Codigo")
        If TxtGridProduto(1) = "" Then TxtGridProduto(1) = TblCons("Nome")
        If TxtGridProduto(2) = "" Then TxtGridProduto(2) = TblCons("Unidade")
        If (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And (Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949") Then
           If TxtGridProduto(19) = "" Then TxtGridProduto(19) = "": TxtGridProduto(20) = ""
           If UCase(TblCons("UnidadePadrao")) <> "KG" Then
               If UnidadeProduto <> "PC" Then
                  TxtGridProduto(2) = "UN"
               Else
                  TxtGridProduto(2) = "PC"
               End If
           Else
               TxtGridProduto(2) = "KG"
           End If
        Else
           If TxtGridProduto(19) = "" Then TxtGridProduto(19) = TblCons("Codigo"): TxtGridProduto(20) = TblCons("Nome")
        End If
        SQL = " SELECT FaturaCusto,Outra_1 ,Outra_2 FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
        Set TblConsTipoMov = AbreTabela.SqlSELECT(SQL)
        '***************************************************************************************************************************
        If ChkUnitario.Value = 1 Then
            If Index = 0 Or Index = 2 Then
                Screen.MousePointer = vbHourglass
                '*******************************************************************************************************************
                IpiDev = 0
                IpiDevolucao = False
                '*******************************************************************************************************************
                TxtGridProduto(0) = MFormat(TxtGridProduto(0), "#####-#")
                '*******************************************************************************************************************
                If Not (IsNull(TblConsTipoMov("FaturaCusto"))) Then
                   VrUnitario = VerificarCusto("CustoFinal", TxtGridProduto(0), "01", TxtDataPedido)
                Else
                    If Not (IsNull(TblConsTipoMov("Outra_2"))) Then
                        VrUnitario = Int(TblCons("Tabela") * 10000 + 0.9) / 10000
                    Else
                        VrUnitario = Int(TblCons("CustoFinal") * 10000 + 0.9) / 10000
                    End If
                    If Not (IsNull(TblConsTipoMov("Outra_1"))) Then
                        If MVal(TblConsTipoMov("Outra_1")) <> 0 Then
                            VrUnitario = Int(VrUnitario * MVal(TblConsTipoMov("Outra_1"))) / 100
                        End If
                    End If
                    If (Mid(TxtCfop, 2) = "101" Or Mid(TxtCfop, 2) = "102" Or Mid(TxtCfop, 2) = "910") Then
                        '***********************************************************************************************************
                        If TxtEmpresa <= "50" Then
                           SQL = " SELECT Praticado FROM VendaComissaoTabCliPro" + Chr(13)
                        Else
                           SQL = " SELECT PraticadoSt2 AS Praticado FROM VendaComissaoTabCliPro" + Chr(13)
                        End If
                        SQL = SQL + " WHERE Cliente = " + MSqlStr(TxtDestinatario) + Chr(13)
                        SQL = SQL + " AND   Produto = " + MSqlStr(TxtGridProduto(0)) + Chr(13)
                        SQL = SQL + " AND   Praticado > 0"
                        Set TblConsComissao = AbreTabela.SqlSELECT(SQL)
                        If TblConsComissao.EOF Then
                            VrUnitario = VerificarPrecoVenda(TxtGridProduto(0), EmpresaBasica, TxtDataPedido)
                            VrUnitario = MFormat(VrUnitario, "999999999#,####")
                        Else
                            VrUnitario = MFormat(TblConsComissao("Praticado"), "999999999#,####")
                        End If
                        Set TblConsComissao = Nothing
                        '***********************************************************************************************************
                        SQL = "SELECT CompraFator,Unidade,ConversorFator,ConversorUnidade FROM CadProduto WHERE Codigo= " + MSqlStr(TxtGridProduto(0))
                        Set TblConsConv = AbreTabela.SqlSELECT(SQL)
                        If TxtGridProduto(2) <> TblConsConv("Unidade") And TxtGridProduto(2) = TblConsConv("ConversorUnidade") Then
                            VrUnitario = Round(VrUnitario * TblConsConv("CompraFator") / TblConsConv("ConversorFator"), 2)
                        End If
                        Set TblConsConv = Nothing
                    Else
                        '***********************************************************************************************************
                        '                                    CUSTO DEVOLUÇÃO
                        '***********************************************************************************************************
                        If (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And (Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949") Then
                            CnpjCpf = Trim(MRight(Left(LblDestinatarioDescricao, Len(LblDestinatarioDescricao) - 12), " "))
                            If EmpresaUnificada = False Or TxtEmpresa = "50" Then
                                DadosGems = VerificarCustoDevol(CnpjCpf, TxtGridProduto(0), TxtDataPedido, TxtEmpresa, True)
                                If DadosGems = "" Or DadosGems = "0" Then
                                   DadosGems = VerificarCustoDevol(CnpjCpf, TxtGridProduto(0), TxtDataPedido, EmpresaCabeca, True)
                                End If
                            End If
                            If EmpresaUnificada = True Then
                               DadosGems = VerificarCustoDevol(CnpjCpf, TxtGridProduto(0), TxtDataPedido, TxtEmpresa, True)
                               If DadosGems = "" Or DadosGems = "0" Then
                                  DadosGems = VerificarCustoDevol(CnpjCpf, TxtGridProduto(0), TxtDataPedido, , True)
                               End If
                            End If
                            VrUnitario = MRight(DadosGems, "$")
                            DadosGems = Trim(MLeft(DadosGems, "$"))
                            TxtObservacao = Replace(TxtObservacao, DadosGems, "")
                            TxtObservacao = TxtObservacao + DadosGems + " "
                            If VrUnitario = 0 Then
                                MsgBox "CUSTO DE DEVOLUÇÃO ZERADO !!!" + Chr(13) + Chr(13) + Chr(13) + "Provavelmente não exista nota de entrada para este Fornecedor" + Chr(13) + TxtDestinatario + " " + LblDestinatarioDescricao, vbCritical, "Atenção ! ! !"
                            End If
                            '*******************************************************************************************************
                            '                                  IPI DEVOLUÇÃO
                            '*******************************************************************************************************
                            If DadosGems <> "" Then
                                IpiDevolucao = True
                                SQL = "SELECT Embalagem,Quantidade,Ipi,BaseIpi FROM EstGemsItem WHERE Registro = " + MSqlStr(Mid(DadosGems, 10, 8)) + " AND Produto = " + MSqlStr(TxtGridProduto(0))
                                Set TblConsIpi = AbreTabela.SqlSELECT(SQL)
                                If MVal(TblConsIpi("BaseIpi")) > 0 Then
                                   IpiDev = VerificarIpiTipi(TxtGridProduto(0))
                                   If IpiDev <> 0 Then
                                      IpiBaseDev = (MVal(TblConsIpi("Ipi")) / (TblConsIpi("Embalagem") * TblConsIpi("Quantidade"))) / (IpiDev / 100)
                                   Else
                                      IpiBaseDev = 0
                                   End If
                                Else
                                   IpiDev = 0
                                   IpiBaseDev = 0
                                End If
                                TxtGridProduto(6) = IpiDev
                                Set TblConsIpi = Nothing
                                '****************************************************************************************************
                            End If
                        End If
                        '************************************************************************************************************
                        '                                    CUSTO TRANSFERÊNCIA
                        '************************************************************************************************************
                        If (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And (Mid(TxtCfop, 2) = "152" Or Mid(TxtCfop, 2) = "409") Then
                            If TxtEmpresa = "50" Then
                                VrUnitario = VerificarCusto("CustoTransferencia", TxtGridProduto(0), "01", TxtDataPedido)
                            Else
                                VrUnitario = VerificarCusto("CustoTransferencia", TxtGridProduto(0), TxtEmpresa, TxtDataPedido)
                            End If
                        End If
                    End If
                End If
                '********************************************************************************************************************
                VrUnitario = MFormat(VrUnitario, "999999999#,####")
                '********************************************************************************************************************
                VrTotal = MFormat(MVal(TxtGridProduto(3)) * VrUnitario, "999999999#,##")
                If MVal(TxtGridProduto(3)) <> 0 Then
                    VrUnitario = MFormat(VrTotal / MVal(TxtGridProduto(3)), "999999999#,####")
                End If
                '********************************************************************************************************************
                If Int(MVal(TxtGridProduto(4)) * 100) <> Int(VrUnitario * 100) Then
                   TxtGridProduto(4) = VrUnitario
                End If
                '********************************************************************************************************************
                Screen.MousePointer = 0
            End If
            '************************************************************************************************************************
            If Index = 5 Then
                If MVal(TxtGridProduto(3)) = 0 And MVal(TxtGridProduto(5)) <> 0 And InStr(TxtObservacao, "COMPLEMENTAR DE PREÇO") = 0 Then
                    Msg = MsgBox("ESTA NOTA É APENAS COMPLEMENTAR DE PREÇO  ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
                    If Msg = vbYes Then
                        TxtObservacao = "NOTA FISCAL COMPLEMENTAR DE PREÇO REFERENTE A N/NF NUM."
                    End If
                End If
            End If
            MascTip = "9999999#.####": MascCpo = MNull(VrUnitario): Mascara
            If Index = 3 Or Index = 4 Or Index = 5 Then
                If Index = 4 Then
                    If MVal(TxtGridProduto(4)) = 0 Then TxtGridProduto(4) = MascRet
                    If UnitarioOld <> MVal(TxtGridProduto(4)) Then
                        Msg = MsgBox("Deseja assumir este unitário ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
                        If Msg = vbYes Then
                            NewTotal = Int((MVal(TxtGridProduto(3)) * MVal(TxtGridProduto(4))) * 10000 + 0.5) / 10000
                            If InStr(TxtObservacao, "COMPLEMENTAR DE PREÇO") = 0 Then TxtGridProduto(5) = MascRet
                            VrTotal = MFormat(NewTotal, "9999999#.##")
                            VrUnitario = MVal(TxtGridProduto(4))
                            TxtGridProduto(9) = "0"
                            TxtGridProduto(5) = VrTotal
                            TxtGridProduto(11) = ""
                            TxtGridProduto(6).SetFocus
                            GoTo 1000
                        End If
                    End If
                End If
                If InStr(TxtObservacao, "COMPLEMENTAR DE PREÇO") = 0 Then
                    If Index = 3 Or Index = 5 Then
                        If MVal(TxtGridProduto(3)) <> 0 Then
                            If Index = 5 Then VrTotalItem = MVal(TxtGridProduto(5))
                            If MVal(TxtGridProduto(5)) = 0 Then TxtGridProduto(5) = MFormat(VrTotal, "9999999#.##")
                            If MVal(TxtGridProduto(5)) <> 0 And InStr(TxtObservacao, "COMPLEMENTAR DE PREÇO") = 0 Then
                                VrUnitarioNew = MVal(TxtGridProduto(5)) / MVal(TxtGridProduto(3))
                                If Int(MVal(TxtGridProduto(4) * 100)) <> Int(VrUnitarioNew * 100) Then
                                   TxtGridProduto(4) = MFormat(VrUnitarioNew, "9999999#.####")
                                End If
                            End If
                        End If
                        MascTip = "9999999#,##": MascCpo = Round(MVal(TxtGridProduto(3)) * MVal(TxtGridProduto(4)), 2): Mascara  ' JR/DON
                        TxtGridProduto(5) = MascRet
                        If Index = 5 And VrTotalItem <> MVal(TxtGridProduto(5)) Then
                            VrDesconto = MVal(TxtGridProduto(5)) - VrTotalItem
                            MascTip = "9999999#.##": MascCpo = VrDesconto: Mascara
                            TxtGridProduto(9) = MascRet
                        End If
                    End If
                End If
                If Index = 3 And Ms_EstoqueOnLineOk = True Then
                    EstoqueOnLine = MVal(MRight(Ms_EstoqueOnLine, ":"))
                    '***********************************************************************************************************
                    SQL = "SELECT CompraFator,Unidade,ConversorFator,ConversorUnidade FROM CadProduto WHERE Codigo= " + MSqlStr(TxtGridProduto(0))
                    Set TblConsConv = AbreTabela.SqlSELECT(SQL)
                    If TxtGridProduto(2) <> TblConsConv("Unidade") And TxtGridProduto(2) = TblConsConv("ConversorUnidade") Then
                        QtdTotal = Round(MVal(TxtGridProduto(3)) * TblConsConv("CompraFator") / TblConsConv("ConversorFator") * 1000, 3) / 1000
                    Else
                        QtdTotal = MVal(TxtGridProduto(3))
                    End If
                    Set TblConsConv = Nothing
                    '***********************************************************************************************************
                    If EstoqueOnLine < QtdTotal Then
                          MsgBox "NÃO HÁ SALDO DE ESTOQUES PARA " + CStr(QtdTotal) + " UNs DO PRODUTO : " + TxtGridProduto(0) + Chr(13) + Chr(13) + Ms_EstoqueOnLine, vbExclamation, "Atenção ! ! !"
                    Else
                          TxtGridProduto(3).ToolTipText = Ms_EstoqueOnLine
                    End If
                End If
                
            End If
        End If
1000
        If FlagVendaPedidoFicha = False And (Index = 0 Or Index = 5 Or Index = 9) Then
            '************************************************************************************************************************
            DecretoCodigo = Vinculo_ProdutoDecreto(TxtGridProduto(0), TxtDataPedido)
            '********************************************************************************************************************
            If TipoOracle = "INDUSTRIA" Or TipoOracle = "TRANSFORMACAO" And InStr(LblDestinatarioDescricao, " P:F ") <> 0 Then
               DecretoCodigo = "0500"
            End If
            '********************************************************************************************************************
            ChaveDecr = DecretoCodigo + "-" + Right(LblDestinatarioDescricao, 2) + "-" + TxtCfop
            '************************************************************************************************************************
            TipoSTrib = Vinculo_ProdutoSTrib(TxtGridProduto(0), TxtDataPedido, ForaEstado, False, True, False)
            '************************************************************************************************************************
            If TipoSTrib <> "ST" Then
                Chave = ChaveDecr
            Else
                '********************************************************************************************************************
                If TipoOracle = "INDUSTRIA" Or TipoOracle = "TRANSFORMACAO" Then
                    If Right(TxtCfop, 3) = "152" Then
                        Chave = DecretoCodigo + "-" + Right(LblDestinatarioDescricao, 2) + "-" + Left(TxtCfop, 1) + "409"
                    Else
                        If Right(TxtCfop, 3) = "102" Then
                           Chave = DecretoCodigo + "-" + Right(LblDestinatarioDescricao, 2) + "-" + Left(TxtCfop, 1) + "405"
                        Else
                           Chave = DecretoCodigo + "-" + Right(LblDestinatarioDescricao, 2) + "-" + Left(TxtCfop, 1) + "401"
                        End If
                    End If
                Else
                    If Right(TxtCfop, 3) = "152" Then
                        Chave = DecretoCodigo + "-" + Right(LblDestinatarioDescricao, 2) + "-" + Left(TxtCfop, 1) + "409"
                    Else
                        Chave = DecretoCodigo + "-" + Right(LblDestinatarioDescricao, 2) + "-" + Left(TxtCfop, 1) + "411"
                    End If
                End If
            End If
            '************************************************************************************************************************
            Set TblCons = Nothing
            '************************************************************************************************************************
            SQL = "SELECT * FROM LivDepartamento WHERE Chave = " + MSqlStr(Chave)
            Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
            If TblConsDecreto.EOF Then
                MsgBox "Departamentos Fiscais/Decretos" + Chr(13) + Chr(13) + "        Não Cadastrado" + Chr(13) + Chr(13) + "CHAVE : " + Chave, vbCritical, "Atenção ! ! !"
                For A = 0 To 20: TxtGridProduto(A) = "": Next A
                    TabNavegacao.Tab = 1: TxtGridProduto(0).SetFocus
                    Exit Sub
                Else
                    Ipi = TblConsDecreto("IpiAliquota")
                    If (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And (Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949") Then
                        Ipi = TxtGridProduto(6)
                    End If
                    Icms = TblConsDecreto("IcmsAliquota")
                    BasedeCalculoIcms = MVal(TblConsDecreto("IcmsBase"))
                    BasedeCalculoIpi = MVal(TblConsDecreto("IpiBase"))
                End If
                '************************************************************************************************************************
                If Not ((Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949")) Then
                   If AliquotaPadrao <> 0 And Icms <> 0 Then Icms = AliquotaPadrao                      ' EMPRESA SAÍDA - EPP MICROEMPRESA
                End If
                '************************************************************************************************************************
                OkMe = False
                For A = 1 To CpoMeQtd
                    If Right(TxtCfop, 3) = Left(CfopME(A), 3) Then OkMe = True: Exit For
                Next A
                If ((MicroEmpresa = True Or FisJur = True) And VendaMe = "X" And TxtEntSai = "S") And OkMe = False Then
                    UfDes = Right(LblDestinatarioDescricao, 2)
                    Aliq = 7: If UfDes = "SP" Then Aliq = 18
                    If UfDes = "ES" Or UfDes = "MG" Or UfDes = "RJ" Or UfDes = "PR" Or UfDes = "RS" Or UfDes = "SC" Then Aliq = 12
                    '********************************************************************************************************************
                    If Not ((Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949")) Then
                        If AliquotaPadrao <> 0 And Aliq <> 0 Then Aliq = AliquotaPadrao                 ' EMPRESA SAÍDA - EPP MICROEMPRESA
                    End If
                    '********************************************************************************************************************
                    BasedeCalculoIcms = 100
                    Icms = UfDes
                End If
                If Not ((TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And (Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949")) Then
                    TxtGridProduto(6) = Ipi                                                                        'Ipi
                End If
                '********************************************************************************************************************
                If (Right(TxtCfop, 3) = "101" Or Right(TxtCfop, 3) = "910") And LogPauta = "X" Then
                   BaseUnitIpi = MVal(MRight(Vinculo_Pauta(TxtGridProduto(0), TxtDataPedido, Right(LblDestinatarioDescricao, 2)), "IPI"))
                   VrIpi = MVal(BaseUnitIpi) * MVal(TxtGridProduto(3))                                            'BaseIpi
                   If MVal(TxtGridProduto(5)) <> 0 Then
                      TxtGridProduto(6) = VrIpi / MVal(TxtGridProduto(5)) * 100
                   End If
                End If
                '********************************************************************************************************************
                TxtGridProduto(7) = Icms                                                                           'Icms
                BaseValorIcms = MVal(TxtGridProduto(5)) + MVal(TxtGridProduto(8)) - MVal(TxtGridProduto(9))
                'NAO USAR PRA IPI POIS NÃO PODE DAR DESCONTO EM IPI
                TxtGridProduto(10) = MFormat(MVal(TxtGridProduto(5)) * BasedeCalculoIpi / 100, "99999999#,##")    'BaseIpi
                TxtGridProduto(11) = MFormat(BaseValorIcms * BasedeCalculoIcms / 100, "99999999#,##")              'BaseIcms
                TxtGridProduto(12) = 100 - BasedeCalculoIcms                                                        'Reducao
                '********************************** DEVOLUÇÃO ***********************************************************************
                If IpiDevolucao = True And MVal(TxtGridProduto(5)) <> 0 Then
                    DifBaseIpi = Abs((IpiBaseDev * MVal(TxtGridProduto(3))) - MVal(TxtGridProduto(5))) / MVal(TxtGridProduto(5)) * 100
                    If DifBaseIpi < 0.01 Then
                       TxtGridProduto(10) = TxtGridProduto(5)                                                       'BaseIpi
                    Else
                       TxtGridProduto(10) = IpiBaseDev * MVal(TxtGridProduto(3))                                   'BaseIpi
                   End If
                End If
                '********************************************************************************************************************
                Set TblConsDepartamento = Nothing
            End If
        End If
        If MVal(TxtGridProduto(9)) < 0 Then TxtGridProduto(9) = "0"
        '********************************************************************************************************************
        For A = 0 To 20
            MascTip = ""
            If A = 0 Then MascTip = "#####-#"              'Produto
            If A = 3 Then MascTip = "999999#,###"          'Quantidade
            If A = 4 Then MascTip = "999999#,####"         'Unitario
            If A = 5 Then MascTip = "99999999#,##"         'Total
            If A = 6 Then MascTip = "9#,######"            'Ipi
            If A = 7 Then MascTip = "99#"                  'Icms
            If A = 8 Then MascTip = "99999999#,##"         'SegFrete
            If A = 9 Then MascTip = "99999999#,##"         'Desconto
            If A = 10 Then MascTip = "99999999#,##"        'BaseIpi
            If A = 11 Then MascTip = "99999999#,##"        'BaseIcms
            If A = 12 Then MascTip = "99#,####"            'Reducao
            If A = 13 Then MascTip = "999999#"             'Volume
            If A = 14 Then MascTip = "999999#,###"         'Pedido
            If A = 15 Then MascTip = "999999#,####"        'Custo
            If A = 16 Then MascTip = "99999999#,##"        'BaseST
            If A = 17 Then MascTip = "99999999#,##"        'ValorST
            If A = 18 Then MascTip = "99999999#,##"        'ValorIpi
            If A = 19 Then MascTip = "#####-#"             'CodOficial
            If A = 20 Then MascTip = ""                    'NomeCodOficial
            If MascTip <> "" Then
                MascCpo = TxtGridProduto(A): Mascara: TxtGridProduto(A) = MascRet
            End If
        Next A
        '****************************************************************************************************************************
        If Len(TxtGridProduto(Index)) <> 0 Then
            '****************************************** CALCULO DE IPI **************************************************************
            If Index = 3 Then
               TxtGridProduto(10) = MVal(TxtGridProduto(5)) * BasedeCalculoIpi / 100                                       'BaseIpi
            End If
            If Index = 3 Or Index = 6 Or Index = 10 Then
               ValorIpi = Round(MVal(TxtGridProduto(10)) * MVal(TxtGridProduto(6)) / 100, 2)
               TxtGridProduto(18) = MFormat(ValorIpi, "99999999#,##")
            End If
            If Index = 18 Then
               If MVal(TxtGridProduto(6)) = 0 Then
                  BaseIpi = 0
               Else
                  BaseIpi = MVal(TxtGridProduto(18)) / (MVal(TxtGridProduto(6)) / 100)
               End If
               TxtGridProduto(10) = MFormat(BaseIpi, "99999999#,##")
            End If
            '****************************************** FICHA DE SEPARAÇÃO **********************************************************
            If FlagVendaPedidoFicha = True Or Left(TxtRegistro, 2) >= "51" Then
                TxtGridProduto(6) = "0,000000"    'Ipi
                TxtGridProduto(7) = "0"           'Icms
                TxtGridProduto(10) = "0,00"       'BaseIpi
                TxtGridProduto(11) = "0,00"       'BaseIcms
                TxtGridProduto(12) = "0,0000"     'Reducao
                TxtGridProduto(16) = "0,00"       'BaseST
                TxtGridProduto(17) = "0,00"       'ValorST
                TxtGridProduto(18) = "0,00"       'ValorIpi
            End If
            '****************************************************************************************************************************
            If Index = 0 And Not ((TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And (Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949")) Then
                TxtGridProduto(19) = TxtGridProduto(0)
                TxtGridProduto(20) = TxtGridProduto(1)
            End If
            '****************************************************************************************************************************
            If Index = 6 Or Index = 7 Then
                If Index = 6 And MVal(Index) <> 0 Then
                    If MVal(TxtGridProduto(11)) = 0 Then TxtGridProduto(11) = Int((MVal(TxtGridProduto(5)) - MVal(TxtGridProduto(9))) * (1 - MVal(TxtGridProduto(12)) / 100))
                End If
            End If
            If Index = 9 Then
                If MVal(TxtGridProduto(9)) > MVal(TxtGridProduto(5)) Then
                    MsgBox "Valor da desconto invalido", vbExclamation, "Atenção ! ! !"
                    TxtGridProduto(Index).SetFocus
                    Exit Sub
                End If
                If MVal(TxtGridProduto(9)) > MVal(TxtGridProduto(5)) * 0.5 Then
                    MsgBox "Valor da desconto superior a 50%", vbExclamation, "Atenção ! ! !"
                End If
            End If
            If Index = 10 Then
                If MVal(TxtGridProduto(10)) > MVal(TxtGridProduto(5)) Then
                    MsgBox "Valor da Base superior ao Total", vbExclamation, "Atenção ! ! !"
                End If
            End If
            If Index = 11 Then
                If MVal(TxtGridProduto(11)) > MVal(TxtGridProduto(5)) + MVal(TxtGridProduto(8)) Then
                    MsgBox "Valor da Base Superior ao Total", vbExclamation, "Atenção ! ! !"
                End If
            End If
         End If
        Exit Sub
Limpar:
        For A = 0 To 20
            TxtGridProduto(A) = ""
        Next A
        Return
End Sub
'*********************************************************************************************************************************
'************************************************** PARCELA **********************************************************************
'*********************************************************************************************************************************
Private Sub TxtParcelaCalcular_DblClick()
    If Trim(TxtParcelaCalcular) = "" Then TxtParcelaCalcular = "X": CalcularParcela: Exit Sub
    If TxtParcelaCalcular = "X" Then TxtParcelaCalcular = "": DisplayParcela: Exit Sub
End Sub
Private Sub TxtParcelaCalcular_GotFocus()
    If FraParcela.Visible = False Then
       TabNavegacao.Tab = TabNavegacao.Tab + 1
       TxtObservacao.SetFocus
       Exit Sub
    End If
    TxtParcelaCalcular.SelStart = 0
    TxtParcelaCalcular.SelLength = Len(TxtParcelaCalcular)
    TxtParcelaCalcular.BackColor = &H80000016
End Sub
Private Sub TxtParcelaCalcular_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtParcelaCalcular_DblClick: KeyAscii = 0
End Sub
Private Sub TxtParcelaCalcular_LostFocus()
    TxtParcelaCalcular.BackColor = &H80000005
End Sub
Private Sub CmdParcela_GotFocus(Index As Integer)
    ScrollParcela.Value = 60
    FraParcelaNavega.Left = -ScrollParcela.Value + 60
End Sub
Private Sub CmdParcela_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdParcela_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then CmdParcela(Index).SetFocus
End Sub
Private Sub CmdParcela_Click(Index As Integer)
    If Index = 3 Then
       Msg = MsgBox("Recalcular parcelas iguais de acordo com o Prazo específico ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
       If Msg = vbYes Then
            CalcularParcela
            DisplayParcela
            TxtGridParcela(0).SetFocus
       End If
       Exit Sub
    End If
    If Index = 2 Then
        SQL = "SELECT SUM(DescontoValor) AS Desconto,SUM(Valor) AS Valor FROM VendaPedidoParcelaTmp"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Desconto = TblCons("Desconto")
        Valor = TblCons("Valor")
        PerDesc = Desconto / Valor * 100
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = "UPDATE VendaPedidoParcelaTmp SET " + Chr(13)
        SQL = SQL + "DescontoData = Vencimento ," + Chr(13)
        SQL = SQL + "DescontoValor = TRUNC (" + MSqlNum(PerDesc) + " *  Valor) /100 "
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "SELECT SUM(DescontoValor) AS Desconto FROM VendaPedidoParcelaTmp"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        AjDesconto = Desconto - TblCons("Desconto")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = "UPDATE VendaPedidoParcelaTmp SET " + Chr(13)
        SQL = SQL + "DescontoValor = DescontoValor + " + MSqlNum(AjDesconto)
        SQL = SQL + "WHERE "
        SQL = SQL + "Ordem = " + MSqlStr("01")
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        DisplayParcela
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtGridParcela(0) = "" Then
        On Error Resume Next
        TxtGridParcela(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE VendaPedidoParcelaTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Ordem = " + MSqlStr(TxtGridParcela(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        '****************************************************************************************************************************
        If TxtGridParcela(8) = "" Then TxtGridParcela(8) = TxtLocal
        '****************************************************************************************************************************
        SQL = "INSERT INTO VendaPedidoParcelaTmp (" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "Ordem," + Chr(13)
        SQL = SQL + "Vencimento," + Chr(13)
        SQL = SQL + "Valor," + Chr(13)
        SQL = SQL + "DescontoData," + Chr(13)
        SQL = SQL + "DescontoValor," + Chr(13)
        SQL = SQL + "Empresa, " + Chr(13)
        SQL = SQL + "Boleto, " + Chr(13)
        SQL = SQL + "Duplicata, " + Chr(13)
        SQL = SQL + "Local) " + Chr(13)
        SQL = SQL + "Values (" + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)
        SQL = SQL + MSqlStr(TxtGridParcela(0)) + "," + Chr(13)
        MascTip = "##/##/####": MascCpo = TxtGridParcela(1): Mascara
        SQL = SQL + MascRetSql + "," + Chr(13)
        MascTip = "9999999#.##": MascCpo = TxtGridParcela(2): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "##/##/####": MascCpo = TxtGridParcela(3): Mascara
        SQL = SQL + MascRetSql + "," + Chr(13)
        MascTip = "9999999#.##": MascCpo = TxtGridParcela(4): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        SQL = SQL + MSqlStr(TxtGridParcela(5)) + ","
        SQL = SQL + MSqlStr(TxtGridParcela(6)) + ","
        SQL = SQL + MSqlStr(TxtGridParcela(7)) + ","
        SQL = SQL + MSqlStr(TxtGridParcela(8)) + ")"
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        If TxtParcelaCalcular = "X" Then
            SQL = "SELECT SUM(Valor) AS Valor FROM VendaPedidoParcelaTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Ajuste = MVal(TxtValorTotal) - TblCons("Valor")
            Set TblCons = Nothing
            '************************************************************************************************************************
            SQL = "UPDATE VendaPedidoParcelaTmp SET " + Chr(13)
            SQL = SQL + "Valor = Valor + " + MSqlNum(Ajuste)
            SQL = SQL + "WHERE "
            SQL = SQL + "Ordem = " + MSqlStr("01")
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " VendaPedidoParcelaTmp.Ordem AS " + DBGridParcela.Columns(0).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoParcelaTmp.Vencimento AS " + DBGridParcela.Columns(1).DataField + "  " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " VendaPedidoParcelaTmp  " + Chr(13)
        SQL = SQL + " ORDER BY VendaPedidoParcelaTmp.Ordem "
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtPrazo = ""
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If TxtPrazo = "" Then
                    TxtPrazo = CStr(CDate(TblCons("Vencimento")) - CDate(TxtDataPedido))
                Else
                    TxtPrazo = TxtPrazo + "/" + CStr(CDate(TblCons("Vencimento")) - CDate(TxtDataPedido))
                End If
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQL)
       End If
    DisplayParcela
    '****************************************************************************************************************************
    Calcular
    '****************************************************************************************************************************
    TxtGridParcela(0).SetFocus
End Sub
Private Sub DisplayParcela()
    '****************************************************************************************************************************
    If GeradoDireto = True Then Exit Sub
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM VendaPedidoParcelaTmp" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) = 0 Then TxtParcelaCalcular = "X"
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp.Ordem AS " + DBGridParcela.Columns(0).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp.Vencimento AS " + DBGridParcela.Columns(1).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp.Valor AS " + DBGridParcela.Columns(2).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp.DescontoData AS " + DBGridParcela.Columns(3).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp.DescontoValor AS " + DBGridParcela.Columns(4).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp.Empresa AS " + DBGridParcela.Columns(5).DataField + ", " + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp.Boleto AS " + DBGridParcela.Columns(6).DataField + ", " + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp.Duplicata AS " + DBGridParcela.Columns(7).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp.Local AS " + DBGridParcela.Columns(8).DataField + " ," + Chr(13)
    SQL = SQL + " CadLocCobranca.Nome AS " + DBGridParcela.Columns(9).DataField + "  " + Chr(13)
    SQL = SQL + " FROM  VendaPedidoParcelaTmp,CadLocCobranca " + Chr(13)
    SQL = SQL + " WHERE VendaPedidoParcelaTmp.Local = CadLocCobranca.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY VendaPedidoParcelaTmp.Ordem "
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridVendaParcela.Close
    TblGridVendaParcela.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridParcela.DataSource = TblGridVendaParcela
    If Not (TblGridVendaParcela.EOF) Then TblGridVendaParcela.MoveLast
    On Error GoTo 0
    '****************************************************************************************************************************
    For A = 0 To 9
        TxtGridParcela(A) = ""
    Next A
    SQL = ""
End Sub
Private Sub DBGridParcela_SelChange(Cancel As Integer)
    For A = 0 To 9
        TxtGridParcela(A) = DBGridParcela.Columns(A)
    Next A
    TxtGridParcela(0).SetFocus
End Sub
Private Sub CmdParcelaFirst_Click()
    If Not (TblGridVendaParcela.EOF) Then TblGridVendaParcela.MoveFirst
    CmdParcelaFirst.SetFocus
End Sub
Private Sub CmdParcelaPrevious_Click()
    On Error Resume Next
    If Not TblGridVendaParcela.BOF Then TblGridVendaParcela.MovePrevious
    If DBGridParcela.Row < 0 Then TblGridVendaParcela.MoveFirst
    CmdParcelaPrevious.SetFocus
End Sub
Private Sub CmdParcelaNext_Click()
    If Not TblGridVendaParcela.EOF Then TblGridVendaParcela.MoveNext
    If DBGridParcela.Row < 0 Then TblGridVendaParcela.MoveLast
    CmdParcelaNext.SetFocus
End Sub
Private Sub CmdParcelaLast_Click()
    If Not (TblGridVendaParcela.EOF) Then TblGridVendaParcela.MoveLast
    CmdParcelaLast.SetFocus
End Sub
Private Sub TxtGridParcela_GotFocus(Index As Integer)
   
    If TxtEntSai = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Tipo de Entrada ou Saida", vbExclamation, "Atenção ! ! !": TxtEntSai.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtEmpresa = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Empresa", vbExclamation, "Atenção ! ! !": TxtEmpresa.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtDestinatario = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Destinatario", vbExclamation, "Atenção ! ! !": TxtDestinatario.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtTipoMovimento = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Tipo de Movimento", vbExclamation, "Atenção ! ! !": TxtTipoMovimento.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtCfop = "" Then TabNavegacao.Tab = 0: MsgBox "Informe CFOP", vbExclamation, "Atenção ! ! !": TxtCfop.SetFocus: Screen.MousePointer = 0: Exit Sub


    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    
    If Index = 1 Then
        If (TxtGridParcela(Index) = "" Or MVal(TxtGridParcela(Index)) = 0) Then
            TxtGridParcela(Index) = CStr(TblWorkEmp("Data"))
        End If
    End If
    If Index = 2 Then
        If (TxtGridParcela(Index) = "" Or MVal(TxtGridParcela(Index)) = 0) Then
            '********************************************************************************************************************
            SQL = " SELECT  Sum(Valor) FROM VendaPedidoParcelaTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblCons(0))) Then
                Saldo = TxtValorTotal - TblCons(0)
            Else
                Saldo = TxtValorTotal
            End If
            Set TblCons = Nothing
            MascTip = "999999999999#,##": MascCpo = Saldo: Mascara
            TxtGridParcela(Index) = MascRet
        End If
    End If
    If Index = 3 Then
        If (TxtGridParcela(Index) = "" Or MVal(TxtGridParcela(Index)) = 0) Then
            TxtGridParcela(Index) = TxtGridParcela(1)
        End If
    End If
    If Index = 5 Then
        If (TxtGridParcela(Index) = "" Or MVal(TxtGridParcela(Index)) = 0) Then
            TxtGridParcela(Index) = CStr(EmpresaBasica)
        End If
    End If
    '****************************************************************************************************************************
    TxtGridParcela(Index).SelStart = 0
    TxtGridParcela(Index).SelLength = Len(TxtGridParcela(Index))
    TxtGridParcela(Index).BackColor = &H80000016
    Scroll = 0
    For A = 0 To Index
        Scroll = Scroll + TxtGridParcela(A).Width
    Next A
    Scroll = Scroll - 8000
    If Scroll < 120 Then Scroll = 120
    ScrollParcela.Value = Scroll
    FraParcelaNavega.Left = -ScrollParcela.Value + 60
End Sub
Private Sub TxtGridParcela_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 6 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridParcela(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridParcela(Index)
            FrmGridCadEmpresa.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridParcela_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 5 Then TxtGridParcela(8).SetFocus: Exit Sub
        If Index = 8 Then CmdParcela(0).SetFocus: Exit Sub
        If Index = 0 And TxtGridParcela(0) = "" Then
            TxtFormaPgto.SetFocus
            Exit Sub
        Else
            Sendkeys "{TAB}"
            Exit Sub
        End If
    End If
    If Index = 0 Then
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridParcela_LostFocus(Index As Integer)
    TxtGridParcela(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridParcela(0) = "" And FocoPoint = False Then
        For A = 0 To 9
            TxtGridParcela(A) = ""
        Next A
        On Error Resume Next
        CalcularPrazo
        Exit Sub
    End If
    If Len(TxtGridParcela(Index)) <> 0 Then
        MascTip = ""
        If Index = 0 Then MascTip = "##"                   'Ordem
        If Index = 1 Then MascTip = "##/##/####"           'Vencimento
        If Index = 2 Then MascTip = "99999999#,##"         'Valor
        If Index = 3 Then MascTip = "##/##/####"           'DescontoData
        If Index = 4 Then MascTip = "99999999#,##"         'DescontoValor
        If Index = 5 Then MascTip = "##"                   'Empresa
        If Index = 8 Then MascTip = "##"                   'Local
        If MascTip <> "" Then
            MascCpo = TxtGridParcela(Index): Mascara: TxtGridParcela(Index) = MascRet
        End If
        If Index = 0 Then
            MascCpo = TxtGridParcela(Index): Mascara: TxtGridParcela(Index) = MascRet
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " VendaPedidoParcelaTmp.Ordem AS " + DBGridParcela.Columns(0).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoParcelaTmp.Vencimento AS " + DBGridParcela.Columns(1).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoParcelaTmp.Valor AS " + DBGridParcela.Columns(2).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoParcelaTmp.DescontoData AS " + DBGridParcela.Columns(3).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoParcelaTmp.DescontoValor AS " + DBGridParcela.Columns(4).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoParcelaTmp.Empresa AS " + DBGridParcela.Columns(5).DataField + ", " + Chr(13)
            SQL = SQL + " VendaPedidoParcelaTmp.Boleto AS " + DBGridParcela.Columns(6).DataField + ", " + Chr(13)
            SQL = SQL + " VendaPedidoParcelaTmp.Duplicata AS " + DBGridParcela.Columns(7).DataField + " ," + Chr(13)
            SQL = SQL + " VendaPedidoParcelaTmp.Local AS " + DBGridParcela.Columns(8).DataField + " ," + Chr(13)
            SQL = SQL + " CadLocCobranca.Nome AS " + DBGridParcela.Columns(9).DataField + "  " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " VendaPedidoParcelaTmp,CadLocCobranca " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " VendaPedidoParcelaTmp.Local = CadLocCobranca.Codigo " + Chr(13)
            SQL = SQL + " AND VendaPedidoParcelaTmp.Ordem = " + MSqlStr(TxtGridParcela(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 1 To 8
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridParcela(A) = TblCons(A)
                        MascTip = "": MascMsg = ""
                        If A = 1 Then MascTip = "##/##/####"                  'Vencimento
                        If A = 2 Then MascTip = "99999999#,##"                'Valor
                        If A = 3 Then MascTip = "##/##/####"                  'DescontoData
                        If A = 4 Then MascTip = "99999999#,##"                'DescontoValor
                        If A = 5 Then MascTip = "##"                          'Empresa
                        If A = 8 Then MascTip = "##"                          'Local
                        If MascTip <> "" Then
                            MascCpo = TxtGridParcela(A): Mascara: TxtGridParcela(A) = MascRet
                        End If
                    Else
                        TxtGridParcela(A) = ""
                    End If
                Next A
            End If
        End If
        If Index = 1 Or Index = 3 Then
            Set Foco = Me.TxtGridParcela(Index)
            MascTip = "##/##/####": MascCpo = TxtGridParcela(Index): Mascara: TxtGridParcela(Index) = MascRet
            If TxtGridParcela(Index) < CDate(TxtDataPedido) Then
                MsgBox "Data Inferior a Data Base do Pedido", vbExclamation, "Atenção ! ! !"
                TxtGridParcela(Index).SetFocus
                Exit Sub
            End If
        End If
        If Index = 2 Then
            SQL = " SELECT  Sum(Valor) FROM VendaPedidoParcelaTmp"
            SQL = SQL + " WHERE"
            SQL = SQL + " ORDEM <> " + MSqlStr(TxtGridParcela(0))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblCons(0))) Then
                Saldo = TblCons(0)
            Else
                Saldo = 0
            End If
            Set TblCons = Nothing
            If MVal(TxtGridParcela(2)) + Saldo > MVal(TxtValorTotal) Then
                If TxtGridParcela(0) <> "01" Then
                    MsgBox "Valor das parcelas superior ao total ," + Chr(13) + "Ajustará a diferença na Ordem 01...", vbExclamation, "Atenção ! ! !"
                Else
                    MsgBox "Valor das parcelas superior ao total", vbExclamation, "Atenção ! ! !"
                    TxtGridParcela(Index).SetFocus
                    Exit Sub
                End If
            End If
        End If
        If Index = 4 Then
            If MVal(TxtGridParcela(4)) > MVal(TxtGridParcela(2)) * 0.5 Then
                MsgBox "Valor da desconto superior a 50%", vbExclamation, "Atenção ! ! !"
                TxtGridParcela(Index).SetFocus
                Exit Sub
            End If
        End If
        If Index = 5 Then
            SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtGridParcela(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                MsgBox "Empresa não Cadastrada", vbExclamation, "Atenção ! ! !"
                TxtGridParcela(Index).SetFocus
            End If
            Set TblCons = Nothing
        End If
        If Index = 8 Then
            SQL = "SELECT * FROM CadLocCobranca WHERE Codigo = " + MSqlStr(TxtGridParcela(Index))
            SQL = SQL + " AND   (" + Chr(13)
    SQL = SQL + "         Banco IN (SELECT Codigo FROM CadBanco " + Vinculo_GrupoEmpresa("WHERE", "Empresa", "Financeiro", TblWorkEmp("Empresa")) + ")"
    SQL = SQL + "         OR" + Chr(13)
    SQL = SQL + "         Banco =  '000'" + Chr(13)
    SQL = SQL + "        )"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                MsgBox "LOCAL Não Cadastrado OU VINCULADO A EMPRESA", vbExclamation, "Atenção !!!"
                TxtGridParcela(Index).SetFocus
            Else
                TxtGridParcela(Index + 1) = TblCons("Nome")
            End If
            Set TblCons = Nothing
        End If
    End If
End Sub
Private Sub TxtFreteItem_DblClick()
    If Trim(TxtFreteItem) = "" Then TxtFreteItem = "X": Sendkeys "{TAB}": DisplayProduto: Exit Sub
    If TxtFreteItem = "X" Then TxtFreteItem = "": Sendkeys "{TAB}": DisplayProduto: Exit Sub
End Sub
Private Sub TxtFreteItem_GotFocus()
    TxtFreteItem.SelStart = 0
    TxtFreteItem.SelLength = Len(TxtFreteItem)
    TxtFreteItem.BackColor = &H80000016
End Sub
Private Sub TxtFreteItem_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFreteItem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtFreteItem_DblClick: KeyAscii = 0
End Sub
Private Sub TxtFreteItem_LostFocus()
    Calcular
    TxtFreteItem.BackColor = &H80000005
End Sub
Private Sub CmdZerar_Click()
    Me.Hide
    Msg = MsgBox("DESEJA ZERAR TODOS OS FRETES E DESCONTOS DOS PRODUTOS  ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
    If Msg = vbYes Then
        Me.Show
        DoEvents
        TxtDescontoItem = ""
        TxtDespAcesItem = ""
        TxtDespAcesAliquota = ""
        SQL = "UPDATE VendaPedidoItemTmp SET "
        SQL = SQL + " SegFrete = " + MSqlStr("0") + ","
        SQL = SQL + " Desconto = " + MSqlStr("0")
        AbreTabela.SqlSELECT (SQL)
        AjustarIcms
        Calcular
        DisplayProduto
        TxtGridProduto(0).SetFocus
    End If
    Me.Show
End Sub
Private Sub TxtDescontoItem_DblClick()
    If Trim(TxtDescontoItem) = "" Then TxtDescontoItem = "X": Sendkeys "{TAB}": AjustarIcms: Calcular: DisplayProduto: Exit Sub
    If TxtDescontoItem = "X" Then TxtDescontoItem = "": Sendkeys "{TAB}": AjustarIcms: Calcular: DisplayProduto: Exit Sub
End Sub
Private Sub TxtDescontoItem_GotFocus()
    TxtDescontoItem.SelStart = 0
    TxtDescontoItem.SelLength = Len(TxtDescontoItem)
    TxtDescontoItem.BackColor = &H80000016
End Sub
Private Sub TxtDescontoItem_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDescontoItem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtDescontoItem_DblClick: KeyAscii = 0
End Sub
Private Sub TxtDescontoItem_LostFocus()
    Calcular
    TxtDescontoItem.BackColor = &H80000005
End Sub
Private Sub Calcular()
    '****************************************************************************************************************************
    If TxtDespAces = "" Then TxtDespAces = "0,00"
    If TxtOutrosDescontos = "" Then TxtOutrosDescontos = "0,00"
    If TxtValorGlobal = "" Then TxtValorGlobal = "0,00"
    If IntegracaoTerceiros = True Then Exit Sub
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then Exit Sub
    '****************************************************************************************************************************
    '****************************************** FICHA DE SEPARAÇÃO **************************************************************
    '****************************************************************************************************************************
    If FlagVendaPedidoFicha = True Or Left(TxtRegistro, 2) >= "51" Then
        SQL = "UPDATE VendaPedidoItemTmp SET " + Chr(13)
        SQL = SQL + " Ipi = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " Icms = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " BaseIpi = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " BaseIcms = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " Reducao = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " BaseST = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " ValorIpi = " + MSqlNum(0)
        AbreTabela.SqlSELECT (SQL)
        DisplayProduto
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '************************ DEVOLUÇÃO DE ICMS ST ******************************************************************************
    '****************************************************************************************************************************
    If TxtDescricaoComplementarOk = "X" And Right(TxtCfop, 3) = "202" Then
        SQL = "SELECT COUNT(*) FROM VendaPedidoItemTmp"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        QtdItem = MVal(TblCons(0))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = "SELECT COUNT(*) FROM VendaPedidoFiscaisTmp"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        QtdItemFiscais = MVal(TblCons(0))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = "DELETE VendaPedidoParcelaTmp "
        AbreTabela.SqlSELECT (SQL)
        TxtParcelaCalcular = ""
        DisplayParcela
        CmdParcela(0).Enabled = False
        '************************************************************************************************************************
        If TxtFiscaisCalcular = "X" Or QtdItemFiscais = 0 Then
            SQL = "DELETE VendaPedidoFiscaisTmp "
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = "INSERT INTO VendaPedidoFiscaisTmp (" + Chr(13)
            SQL = SQL + "Registro," + Chr(13)
            SQL = SQL + "TipoMovimento," + Chr(13)
            SQL = SQL + "Cfop," + Chr(13)
            SQL = SQL + "Aliquota," + Chr(13)
            SQL = SQL + "Decreto," + Chr(13)
            SQL = SQL + "IcmsBase," + Chr(13)
            SQL = SQL + "IcmsSt," + Chr(13)
            SQL = SQL + "IcmsIsento," + Chr(13)
            SQL = SQL + "IcmsOutras," + Chr(13)
            SQL = SQL + "IpiBase," + Chr(13)
            SQL = SQL + "IpiIsento," + Chr(13)
            SQL = SQL + "IpiOutras," + Chr(13)
            SQL = SQL + "IpiCredito )" + Chr(13)
            SQL = SQL + "Values (" + Chr(13)
            SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)                   'Registro
            SQL = SQL + MSqlStr(TxtTipoMovimento) + "," + Chr(13)              'TipoMovimento
            SQL = SQL + MSqlStr(TxtCfop) + "," + Chr(13)                       'Cfop
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                             'Aliquota
            SQL = SQL + MSqlStr("0000") + "," + Chr(13)                        'Decreto
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                             'IcmsBase
            SQL = SQL + MSqlNum(TxtIcmsSt) + "," + Chr(13)                     'IcmsSt
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                             'IcmsIsento
            SQL = SQL + MSqlNum(TxtIcmsSt) + "," + Chr(13)                     'IcmsOutras
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                             'IpiBase
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                             'IpiIsento
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                             'IpiOutras
            SQL = SQL + MSqlNum(0) + ")"                                       'IpiCredito
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            DisplayFiscais
        End If
        '************************************************************************************************************************
        If QtdItem = 0 Then Exit Sub
    End If
    '****************************************************************************************************************************
    SQL = " UPDATE VendaPedidoItemTmp SET " + Chr(13)
    SQL = SQL + " Total = ROUND(Total,2) ,"
    SQL = SQL + " SegFrete = ROUND(SegFrete,2) ,"
    SQL = SQL + " Desconto = ROUND(Desconto,2) ,"
    SQL = SQL + " BaseIpi =  ROUND(BaseIpi,2) ,"
    SQL = SQL + " BaseIcms = ROUND(BaseIcms,2) ,"
    SQL = SQL + " ValorIpi = ROUND(ValorIpi,2) ,"
    SQL = SQL + " Unitario = Total/Quantidade"
    SQL = SQL + " WHERE Quantidade <> 0 "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If DescontoAjustado = False Then
        '************************************************************************************************************************
        AjustarIcms
        DescontoAjustado = True
    End If
    If TxtDescontoItem <> "X" Then
       SQL = "SELECT SUM(Total),SUM(Desconto) FROM VendaPedidoItemTmp"
       Set TblCons = AbreTabela.SqlSELECT(SQL)
       SumTotal = MVal(TblCons(0))
       SumDesconto = MVal(TblCons(1))
       Set TblCons = Nothing
       If SumDesconto <> 0 Then
          SumPerDesc = SumDesconto / SumTotal
          SQL = " UPDATE VendaPedidoItemTmp SET " + Chr(13)
          SQL = SQL + " Desconto = TRUNC(Total * " + MSqlNum(SumPerDesc) + "  * 100) / 100"
          SQL = SQL + " WHERE Quantidade <> 0 "
          SQL = SQL + " AND (Quantidade * Unitario - Desconto)  <> (Total - Desconto) "
          AbreTabela.SqlSELECT (SQL)
       End If
       SQL = "SELECT SUM(Desconto) FROM VendaPedidoItemTmp"
       Set TblCons = AbreTabela.SqlSELECT(SQL)
       DescontoAtual = SumDesconto - TblCons(0)
       Set TblCons = Nothing
       If DescontoAtual <> 0 Then
          SQL = " UPDATE VendaPedidoItemTmp SET " + Chr(13)
          SQL = SQL + " Desconto = Desconto + " + MSqlNum(DescontoAtual) + Chr(13)
          SQL = SQL + " WHERE " + Chr(13)
          SQL = SQL + " ROWNUM  = 1"
          AbreTabela.SqlSELECT (SQL)
       End If
    End If
    '****************************************************************************************************************************
    '********************************************* COMPLEMENTO DE ICMS **********************************************************
    '****************************************************************************************************************************
    If TxtContabilCalcular = "" And TxtFiscaisCalcular = "X" And MVal(TxtIcms) <> 0 Then
        CalcularFiscais
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* COMPLEMENTO DE IPI ***********************************************************
    '****************************************************************************************************************************
    If TxtContabilCalcular = "" And TxtFiscaisCalcular = "X" And MVal(TxtIpi) <> 0 Then
        CalcularFiscais
        Exit Sub
    End If
    If TxtContabilCalcular = "" Then Exit Sub
    Screen.MousePointer = vbHourglass
    TotalIpi = 0
    TotalSegFrete = 0
    TotalOutrosDescontos = 0
    TotalDesconto = 0
    TotalBaseIpi = 0
    TotalBaseIcms = 0
    TotalBaseIcmsST = 0
    TotalIcmsST = 0
    TotalBaseIcmsDevST = 0
    TotalValorContabil = 0
    TotalValorTotal = 0
    TotalPesoLiquido = 0
    TotalPesoBruto = 0
    TotalVolume = 0
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Produto AS " + DBGridProduto.Columns(0).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Quantidade AS " + DBGridProduto.Columns(3).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Unitario AS " + DBGridProduto.Columns(4).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Total AS " + DBGridProduto.Columns(5).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Ipi AS " + DBGridProduto.Columns(6).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Icms AS " + DBGridProduto.Columns(7).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.SegFrete AS " + DBGridProduto.Columns(8).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Desconto AS " + DBGridProduto.Columns(9).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.BaseIpi AS " + DBGridProduto.Columns(10).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.BaseIcms AS " + DBGridProduto.Columns(11).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Reducao AS " + DBGridProduto.Columns(12).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Volume AS " + DBGridProduto.Columns(13).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Pedido AS " + DBGridProduto.Columns(14).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.Custo AS " + DBGridProduto.Columns(15).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.BaseST AS " + DBGridProduto.Columns(16).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.ValorST AS " + DBGridProduto.Columns(17).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.ValorIpi AS " + DBGridProduto.Columns(18).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoItemTmp.CodOficial AS " + DBGridProduto.Columns(19).DataField + " ," + Chr(13)
    SQL = SQL + " CadProduto.Nome " + DBGridProduto.Columns(20).DataField + "  " + Chr(13)
    SQL = SQL + " FROM  VendaPedidoItemTmp,CadProduto"
    SQL = SQL + " WHERE VendaPedidoItemTmp.CodOficial = CadProduto.Codigo"
    SQL = SQL + " ORDER BY VendaPedidoItemTmp.Produto"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VlTotalBaseIcms = 0
    VlTotalIcms = 0

    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            TotalValorContabil = TotalValorContabil + TblCons("Total")
            TotalValorTotal = TotalValorTotal + TblCons("Total")
            TotalIpi = TotalIpi + TblCons("ValorIpi")
            '********************************************************************************************************************
                '****************************************************************************************************************
                TipoSTrib = Vinculo_ProdutoSTrib(TblCons("Produto"), TxtDataPedido, ForaEstado, False, True, False)
                '****************************************************************************************************************
            If TipoSTrib = "ST" And TxtTipoMovimento = 810 And TipoDestinatario <> "20" Then
                SQL = " SELECT * FROM (" + Chr(13)
                SQL = SQL + "           SELECT Decreto,ROWNUM AS Ordem" + Chr(13)
                SQL = SQL + "           FROM  CadProdutoDecreto" + Chr(13)
                SQL = SQL + "           WHERE Codigo = " + MSqlStr(TblCons(0)) + Chr(13)
                SQL = SQL + "           AND   Data  <= " + MSqlDat(TxtDataPedido) + Chr(13)
                SQL = SQL + "           ORDER BY Data DESC" + Chr(13)
                SQL = SQL + "          )"
                SQL = SQL + " WHERE Ordem = 2"
                Set TblConsDecr = AbreTabela.SqlSELECT(SQL)
                SQL = " SELECT * FROM LIVDEPARTAMENTO WHERE DEPARTAMENTO = " + MSqlStr(TblConsDecr(0)) + Chr(13)
                SQL = SQL + "AND UF = " + AspTip + "SP" + AspTip + Chr(13)
                SQL = SQL + "AND CFOP = " + AspTip + "5202" + AspTip
                Set TblConsLiv = AbreTabela.SqlSELECT(SQL)
                Aliquota = TblConsLiv(5)
                VlTotalIcms = VlTotalIcms + (TblCons("Total") * (Aliquota) / 100)
                TotalSegFrete = TotalSegFrete + TblCons("SegFrete")
                TotalDesconto = TotalDesconto + TblCons("Desconto")
                TotalValorContabil = TotalValorContabil - TblCons("Desconto")
                TotalBaseIpi = TotalBaseIpi + TblCons("BaseIpi")
                VlTotalBaseIcms = VlTotalBaseIcms + (TblCons("Total") - TblCons("Desconto"))
                
            End If
            If TipoSTrib = "ST" And TxtTipoMovimento = 810 And TipoDestinatario = "20" Then
                VlTotalIcms = 0
                TotalBaseIcms = 0
                
            End If
            If TipoSTrib <> "ST" Then 'And TxtTipoMovimento <> 810 Then
                TotalIcms = TotalIcms + Int(TblCons("BaseIcms") * TblCons("Icms") + 0.5) / 100
                TotalSegFrete = TotalSegFrete + TblCons("SegFrete")
                TotalDesconto = TotalDesconto + TblCons("Desconto")
                TotalValorContabil = TotalValorContabil - TblCons("Desconto")
                TotalBaseIpi = TotalBaseIpi + TblCons("BaseIpi")
                TotalBaseIcms = TotalBaseIcms + TblCons("BaseIcms") - TblCons("Desconto")
                
            End If
            '********************************************************************************************************************
            
            If TipoDestinatario <> "20" And TipoOracle <> "TRANSFORMACAO" Then
                TotalBaseIcmsDevST = TotalBaseIcmsDevST + Int(TblCons("BaseST") * 100 + 0.5) / 100
                TotalIcmsDevSt = TotalIcmsDevSt + Int(TblCons("ValorST") * 100 + 0.5) / 100
            Else
                TotalBaseIcmsST = TotalBaseIcmsST + Int(TblCons("BaseST") * 100 + 0.5) / 100
                TotalIcmsST = TotalIcmsST + Int(TblCons("ValorST") * 100 + 0.5) / 100
            End If
            '********************************************************************************************************************
            TblCons.MoveNext
        Wend
        If TotalValorTotal <> 0 Then
            If TxtFreteItem <> "X" Then
                PerFrete = ((TotalSegFrete) / (TotalValorTotal - TotalSegFrete + TotalDesconto))
            Else
                PerFrete = 0
            End If
            If TxtDescontoItem <> "X" Then
                PerDesconto = ((TotalDesconto) / (TotalValorTotal - TotalSegFrete + TotalDesconto))
            Else
                PerDesconto = 0
            End If
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                '************************************************************************************************************
                'C U S T O
                '************************************************************************************************************
                SQL = " SELECT CreditoIcms, DebitoIpi, PesoLiquido, PesoBruto,Capacidade FROM CadProduto WHERE Codigo =  " + MSqlStr(TblCons("Produto"))
                Set TblConsPro = AbreTabela.SqlSELECT(SQL)
                '************************************************************************************************************
                If Not (TblConsPro.EOF) Then
                    '********************************************************************************************************
                    PLiquido = TblConsPro("PesoLiquido")
                    PBruto = TblConsPro("PesoBruto")
                    If PLiquido = 0 And PBruto <> 0 Then PLiquido = PBruto
                    If PBruto < PLiquido Then PBruto = PLiquido
                    TotalPesoLiquido = TotalPesoLiquido + TblCons("Quantidade") * PLiquido
                    TotalPesoBruto = TotalPesoBruto + TblCons("Quantidade") * PBruto
                    TotalVolume = TotalVolume + TblCons("Volume")
                    '********************************************************************************************************
                    CUSTO = TblCons("Unitario")
                    If TxtFreteItem = "X" Then
                        CUSTO = CUSTO + (TblCons("SegFrete") / TblCons("Quantidade"))
                    Else
                        CUSTO = CUSTO + TblCons("Unitario") * PerFrete
                    End If
                    If TxtDescontoItem = "X" Then
                        CUSTO = CUSTO - (TblCons("Desconto") / TblCons("Quantidade"))
                    Else
                        CUSTO = CUSTO - TblCons("Unitario") * PerDesconto
                    End If
                    If Not (IsNull(TblConsPro("CreditoIcms"))) Then
                        If TblConsPro("CreditoIcms") = "X" Then
                            CUSTO = CUSTO - TblCons("BaseIcms") / TblCons("Quantidade") * TblCons("Icms") / 100
                        End If
                    End If
                    If Not (IsNull(TblConsPro("DebitoIpi"))) Then
                        If TblConsPro("DebitoIpi") = "X" Then
                            CUSTO = CUSTO + TblCons("ValorIpi") / TblCons("Quantidade")
                        End If
                    End If
                    Set TblConsPro = Nothing
                    CUSTO = CUSTO * TblCons("Quantidade")
                    If CUSTO <> TblCons("Custo") Then
                        SQL = "UPDATE VendaPedidoItemTmp SET "
                        SQL = SQL + " Custo = " + MSqlNum(CUSTO)
                        SQL = SQL + " WHERE Produto = " + MSqlStr(TblCons("Produto"))
                        AbreTabela.SqlSELECT (SQL)
                    End If
                End If
                TblCons.MoveNext
            Wend
        End If
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If EmpresaBasica > "50" Then TotalValorContabil = 0
    '****************************************************************************************************************************
    'D E S C O N T O    I C M S
    '****************************************************************************************************************************
    If OrgaoPublico = True Then
        TotalOutrosDescontos = TotalOutrosDescontos + TotalIcms
        TotalValorContabil = TotalValorContabil - TotalIcms
        TotalValorTotal = TotalValorTotal - TotalIcms
    Else
        '************************************************************************************************************************
        'OUTROS DESCONTOS
        TotalValorTotal = TotalValorTotal - MVal(TxtOutrosDescontos) + MVal(TxtIcmsSt) + MVal(TxtIcmsDevSt)
        TotalValorContabil = TotalValorContabil - MVal(TxtOutrosDescontos) + MVal(TxtIcmsSt) + MVal(TxtIcmsDevSt)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    'DESPESA ACESSORIA
    '****************************************************************************************************************************
    TotalValorContabil = TotalValorContabil + MVal(TxtDespAces)
    TotalValorTotal = TotalValorTotal + MVal(TxtDespAces)
    '****************************************************************************************************************************
    'FRETE
    '****************************************************************************************************************************
    TotalValorContabil = TotalValorContabil + MVal(TxtSegFrete)
    '****************************************************************************************************************************
    'SERVIÇOS
    '****************************************************************************************************************************
    SQL = " SELECT SUM(Total) AS TotalVrServicos,  SUM(Total * Iss / 100) AS TotalIss FROM VendaPedidoServTmp"
    Set TblConsServ = AbreTabela.SqlSELECT(SQL)
    TotalVrServicos = TblConsServ("TotalVrServicos")
    TotalIss = TblConsServ("TotalIss")
    TotalValorContabil = TotalValorContabil + MVal(TotalVrServicos)
    TotalValorTotal = TotalValorTotal + MVal(TotalVrServicos)
    '****************************************************************************************************************************
    If TipoOracle = "INDUSTRIA" Or ((TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And (Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949")) Then
        MascTip = "999999999999#,##": MascCpo = MStr(TotalIpi): Mascara: TxtIpi = MascRet
    Else
        TotalValorContabil = TotalValorContabil + MVal(TxtIpi)
        TotalValorTotal = TotalValorTotal + MVal(TxtIpi)
    End If
    '****************************************************************************************************************************
    If FlagVendaPedidoFicha = True Or Left(TxtRegistro, 2) >= "51" Then
       TotalValorContabil = "0,00"
    End If
    '****************************************************************************************************************************
    MascTip = "999999999999#,##": MascCpo = MStr(TotalSegFrete): Mascara: TxtSegFrete = MascRet
    MascTip = "999999999999#,##": MascCpo = MStr(TotalDesconto): Mascara: TxtDesconto = MascRet
    '****************************************************************************************************************************
    MascTip = "999999999999#,##": MascCpo = MStr(TotalBaseIpi): Mascara: TxtBaseIpi = MascRet
    MascTip = "999999999999#,##": MascCpo = MStr(TotalValorContabil): Mascara: TxtValorContabil = MascRet
    MascTip = "999999999999#,##": MascCpo = MStr(TotalValorTotal): Mascara: TxtValorTotal = MascRet
    MascTip = "99999999#,###": MascCpo = MStr(TotalPesoLiquido): Mascara: TxtPesoLiquido = MascRet
    MascTip = "99999999#,###": MascCpo = MStr(TotalPesoBruto): Mascara: TxtPesoBruto = MascRet
    MascTip = "99999999#": MascCpo = MStr(TotalVolume): Mascara: TxtVolume = MascRet
    '****************************************************************************************************************************
    If TipoOracle <> "TRANSFORMACAO" Then
        If TxtCfop = "6202" Or TxtCfop = "7202" Then
                TotalBaseIcmsST = 0
                TotalIcmsST = 0
                MascTip = "999999999999#,##": MascCpo = MStr(MVal(TotalBaseIcmsST)): Mascara: TxtBaseIcmsSt = MascRet
                TxtIcmsSt = PFormat(TotalIcmsST, "999999999999#,##")
        Else
            If TipoDestinatario <> "20" And TipoOracle = "VAREJO" And TotalBaseIcmsST > 0 And Not ((Mid(TxtCfop, 2) = "201" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949" Or Mid(TxtCfop, 2) = "411") And Right(LblDestinatarioDescricao, 2) = EmpresaUF) Then
                MascTip = "999999999999#,##": MascCpo = MVal(TotalBaseIcmsST): Mascara: TxtBaseIcmsSt = MascRet
                MascTip = "999999999999#,##": MascCpo = MVal(TotalIcmsST) - MVal(TotalIcms): Mascara: TxtIcmsSt = MascRet
            Else
                MascTip = "999999999999#,##": MascCpo = MStr(MVal(TotalBaseIcmsDevST)): Mascara: TxtBaseIcmsDevSt = MascRet
                TxtIcmsDevSt = PFormat(TotalIcmsDevSt, "999999999999#,##")
            End If
        End If
    End If
    '****************************************************************************************************************************
    If TipoDestinatario <> "20" And TipoOracle = "TRANSFORMACAO" And Right(LblDestinatarioDescricao, 2) = EmpresaUF Then
        MascTip = "999999999999#,##": MascCpo = MStr(MVal(TotalBaseIcmsST)): Mascara: TxtBaseIcmsSt = MascRet
        MascTip = "999999999999#,##": MascCpo = MVal(TotalIcmsST): Mascara: TxtIcmsSt = MascRet
    End If
    '****************************************************************************************************************************
    If TipoDestinatario <> "20" And TipoOracle = "VAREJO" And Mid(TxtCfop, 1, 1) >= "5" And Right(TxtCfop, 3) <> "202" Then
        TotalIcmsST = 0
        TxtIcmsSt = PFormat(TotalIcmsST, "999999999999#,##")
    End If
    '****************************************************************************************************************************
    MascTip = "999999999999#,##": MascCpo = MStr(MVal(TotalVrServicos)): Mascara: TxtVrServicos = MascRet
    MascTip = "999999999999#,##": MascCpo = MStr(MVal(TotalIss)): Mascara: TxtVrIss = MascRet
    '****************************************************************************************************************************
1000
    CalcularFiscais
    If TxtParcelaCalcular = "X" Then
        CalcularParcela
        DisplayParcela
    End If
   '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CalcularFiscais()
    If IntegracaoTerceiros = True Then Exit Sub
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then Exit Sub
    '****************************************************************************************************************************
    If TxtCanceladoOk = "X" Then Exit Sub
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    If TxtRegistro = "" Then Exit Sub
    If LblDestinatarioDescricao = "" Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* CIAP *************************************************************************
    '****************************************************************************************************************************
    If TxtFiscaisCalcular = "" And TxtEntSai = "E" And Right(TxtCfop, 3) = "604" Then Exit Sub
    '****************************************************************************************************************************
    If TxtFiscaisCalcular = "" Then GoTo 10000
    '****************************************************************************************************************************
    Dim CfopBase As String
    Dim Chave(200) As String
    Dim BaseContabil(200) As Double
    Dim BaseSt(200) As Double
    Dim IcmsBase(200) As Double
    Dim IcmsValor(200) As Double
    Dim IcmsStValor(200) As Double
    Dim IpiValor(200) As Double
    '****************************************************************************************************************************
    SQL = "DELETE VendaPedidoFiscaisTmp " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************** FICHA DE SEPARAÇÃO **************************************************************
    '****************************************************************************************************************************
    If FlagVendaPedidoFicha = True Or Left(TxtRegistro, 2) >= "51" Then
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* COMPLEMENTO DE ICMS E IPI ****************************************************
    '****************************************************************************************************************************
    If (TxtContabilCalcular = "" And TxtFiscaisCalcular = "X" And MVal(TxtIcms) <> 0 And MVal(TxtValorContabil) = 0) Or (TxtContabilCalcular = "" And TxtFiscaisCalcular = "X" And MVal(TxtIpi) <> 0 And MVal(TxtValorContabil) = MVal(TxtIpi)) Then
        SQL = "INSERT INTO VendaPedidoFiscaisTmp (" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "TipoMovimento," + Chr(13)
        SQL = SQL + "Cfop," + Chr(13)
        SQL = SQL + "Aliquota," + Chr(13)
        SQL = SQL + "Decreto," + Chr(13)
        SQL = SQL + "IcmsBase," + Chr(13)
        SQL = SQL + "IcmsSt," + Chr(13)
        SQL = SQL + "IcmsIsento," + Chr(13)
        SQL = SQL + "IcmsOutras," + Chr(13)
        SQL = SQL + "IpiBase," + Chr(13)
        SQL = SQL + "IpiIsento," + Chr(13)
        SQL = SQL + "IpiOutras," + Chr(13)
        SQL = SQL + "IpiCredito )" + Chr(13)
        SQL = SQL + "Values (" + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)                     'Registro
        SQL = SQL + MSqlStr(TxtTipoMovimento) + "," + Chr(13)                'TipoMovimento
        SQL = SQL + MSqlStr(TxtCfop) + "," + Chr(13)                         'Cfop
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                             'Aliquota
        SQL = SQL + MSqlStr("0000") + "," + Chr(13)                          'Decreto
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                             'IcmsBase
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                             'IcmsSt
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                             'IcmsIsento
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                             'IcmsOutras
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                             'IpiBase
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                             'IpiIsento
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                             'IpiOutras
        If TxtContabilCalcular = "" And TxtFiscaisCalcular = "X" And MVal(TxtIpi) <> 0 Then
            SQL = SQL + MSqlNum(TxtIpi) + ")"                                'IpiCredito
            TxtValorContabil = PFormat(TxtIpi, "999999999999#,##")
            TxtValorContabil = PFormat(TxtIpi, "999999999999#,##")
        Else
            SQL = SQL + MSqlStr("0") + ")"                                    'IpiCredito
            TxtValorContabil = PFormat(0, "999999999999#,##")
            TxtValorContabil = PFormat(0, "999999999999#,##")
        End If
        AbreTabela.SqlSELECT (SQL)
        DisplayFiscais
        Exit Sub
    End If
    '********************************************************************************************************************************
    If TxtFiscaisCalcular = "X" And TxtEmpresa <= "50" Then
        Cfop = TxtCfop
        '****************************************************************************************************************************
        If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
            Cfop = TxtCfop
        Else
            If TxtTipoMovimento = "001" Then Cfop = Left(TxtCfop, 1) + "929"
        End If
        '****************************************************************************************************************************
        'AJUSTAR ALIQUOTAS
        '****************************************************************************************************************************
        SQL = "SELECT * FROM VendaPedidoItemTmp ORDER BY Produto"
        Set TblConsProdutoItem = AbreTabela.SqlSELECT(SQL)
        '****************************************************************************************************************************
        OkkBase = False
        OkkProduto = False
        '****************************************************************************************************************************
        TotalBaseCalculoIcms = 0
        TotalIcms = 0
        TotalBaseCalculoST = 0
        TotalCalculoST = 0
        TotalProdutos = 0
         '****************************************************************************************************************************
        'ACESSORIO + DESCONTO ICMS
        '****************************************************************************************************************************
        'ORGÃO PUBLICO
        '********************************************************************************************************************************
        If OrgaoPublico = True Then
            TxtOutrosDescontos = "0"
        End If
        '********************************************************************************************************************************
        If (MVal(TxtValorContabil) + MVal(TxtOutrosDescontos) - MVal(TxtDespAces) - MVal(TxtIpi)) <> 0 Then
            If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Or TipoOracle = "COMERCIO" Then
               PerDesc = 1 - (MVal(TxtOutrosDescontos) - MVal(TxtDespAces)) / (MVal(TxtValorContabil - MVal(TxtDespAces) + MVal(TxtOutrosDescontos) - MVal(TxtIpi)))
            Else
               If (MVal(TxtValorContabil) - MVal(TxtDespAces) + MVal(TxtOutrosDescontos)) <> 0 Then
                   PerDesc = 1 - (MVal(TxtOutrosDescontos) - MVal(TxtDespAces)) / (MVal(TxtValorContabil - MVal(TxtDespAces) + MVal(TxtOutrosDescontos)))
               Else
                   PerDesc = 1
               End If
            End If
        Else
            PerDesc = 1
        End If
        '****************************************************************************************************************************
        If Not (TblConsProdutoItem.EOF) Then
            TblConsProdutoItem.MoveFirst
            '****************************************************************************************************************************
            DifDesc = MVal(TxtOutrosDescontos) + MVal(TxtDesconto) - MVal(TxtDespAces)
            AlqDesc = 0
            AlqDescTot = 0
            PosDesc = 0
            PosDescSt = 0
            PosDescTot = 0
            PosDescTotSt = 0
            MaxDesc = 0
            MaxDescTot = 0
            '****************************************************************************************************************************
            While Not (TblConsProdutoItem.EOF)
                OkkProduto = True
                '****************************************************************************************************************************
                Cfop = TxtCfop
                '****************************************************************************************************************************
                If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
                    Cfop = TxtCfop
                Else
                    If TxtTipoMovimento = "001" Then Cfop = Left(TxtCfop, 1) + "929"
                End If
                '********************************************************************************************************************
                '************************************* PRODUTO **********************************************************************
                '********************************************************************************************************************
                SQL = "SELECT VendaMe FROM CadProduto WHERE Codigo = " + MSqlStr(TblConsProdutoItem("Produto"))
                Set TblConsProduto = AbreTabela.SqlSELECT(SQL)
                VendaMe = MNull(TblConsProduto("VendaMe"))
                '********************************************************************************************************************
                DecretoCodigo = Vinculo_ProdutoDecreto(TblConsProdutoItem("Produto"), TxtDataPedido)
                '********************************************************************************************************************
                If TipoOracle = "INDUSTRIA" Or TipoOracle = "TRANSFORMACAO" And InStr(LblDestinatarioDescricao, " P:F ") <> 0 Then
                   DecretoCodigo = "0500"
                End If
                '********************************************************************************************************************
                ChaveDecr = DecretoCodigo + "-" + Right(LblDestinatarioDescricao, 2) + "-" + TxtCfop
                '****************************************************************************************************************
                TipoSTrib = Vinculo_ProdutoSTrib(TblConsProdutoItem("Produto"), TxtDataPedido, ForaEstado, False, True, False)
                '****************************************************************************************************************
                If TipoSTrib = "ST" Or TipoSTrib = "TS" Then
                    If Right(TxtCfop, 3) = "152" Then
                        ChaveDecr = DecretoCodigo + "-" + Right(LblDestinatarioDescricao, 2) + "-" + Left(TxtCfop, 1) + "409"    ' TRANSF.SUB.TRIB
                    End If
                    If Right(TxtCfop, 3) = "202" Then
                        ChaveDecr = DecretoCodigo + "-" + Right(LblDestinatarioDescricao, 2) + "-" + Left(TxtCfop, 1) + "411"    ' DEVOL.SUB.TRIB
                    End If
                    If Right(TxtCfop, 3) = "102" Then
                        ChaveDecr = DecretoCodigo + "-" + Right(LblDestinatarioDescricao, 2) + "-" + Left(TxtCfop, 1) + "405"    ' VENDA SUB.TRIB
                        ChaveDecrGaz = DecretoCodigo + "-" + Right(LblDestinatarioDescricao, 2) + "-" + Left(TxtCfop, 1) + "656" ' VENDA SUB.TRIB GAZ
                    End If
                    If TxtCfop = "1102" Then
                        ChaveDecr = DecretoCodigo + "-" + Right(LblDestinatarioDescricao, 2) + "-" + "1403"                       ' COMPRA SUB.TRIB
                    End If
                    If Right(TxtCfop, 3) = "101" And Mid(LblDestinatarioDescricao, 24, 1) <> "F" Then
                        ChaveDecr = DecretoCodigo + "-" + Right(LblDestinatarioDescricao, 2) + "-" + Left(TxtCfop, 1) + "401"    ' VENDA SUB.TRIB ANTECIPADA
                    End If
                    Cfop = Right(ChaveDecr, 4)
                End If
                '********************************************************************************************************************
                'PRODUTO : 00000-0
                '********************************************************************************************************************
                If TblConsProdutoItem("Produto") = "00000-0" Then
                    SQL = "SELECT Decreto FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
                    Set TblConsDec = AbreTabela.SqlSELECT(SQL)
                    If Not (IsNull(TblConsDec("Decreto"))) Then
                        ChaveDecr = TblConsDec("Decreto") + Mid(ChaveDecr, 5)
                    End If
                    Set TblConsDec = Nothing
                End If
                '********************************************************************************************************************
                SQL = "SELECT * FROM LivDepartamento WHERE Chave = " + MSqlStr(ChaveDecr)
                If Right(ChaveDecr, 3) = "405" Then
                    SQL = SQL + " OR  Chave = " + MSqlStr(ChaveDecrGaz)
                End If
                Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
                '********************************************************************************************************************
                If Not (TblConsDecreto.EOF) Then
                    TipoSTrib = TblConsDecreto("IcmsSituacao")
                    TipoMovimentoDefault = TblConsDecreto("TipoMovimento")
                    Ipi = TblConsDecreto("IpiAliquota")
                    '********************************************************************************************************************
                    '   PAUTA
                    '********************************************************************************************************************
                    If (Right(TxtCfop, 3) = "101" Or Right(TxtCfop, 3) = "910") And LogPauta = "X" Then
                       BaseUnitIpi = MVal(MRight(Vinculo_Pauta(TblConsProdutoItem("Produto"), TxtDataPedido, Right(LblDestinatarioDescricao, 2)), "IPI"))
                       VrIpi = MVal(BaseUnitIpi) * MVal(TblConsProdutoItem("Quantidade"))                   ' BaseIpi
                       If MVal(TblConsProdutoItem("BaseIpi")) <> 0 Then
                          Ipi = MVal(VrIpi / MVal(TblConsProdutoItem("BaseIpi")) * 100)
                       End If
                    End If
                    '********************************************************************************************************************
             
                    '********************************************************************************************************************
                    '   DEVOLUÇÃO
                    '********************************************************************************************************************
                    If Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949" Then
                       Ipi = TblConsProdutoItem("Ipi")
                    End If
                    '********************************************************************************************************************
                    Icms = TblConsDecreto("IcmsAliquota")
                    '********************************************************************************************************************
                    If Not ((Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949")) Then
                        If AliquotaPadrao <> 0 And Icms <> 0 Then Icms = AliquotaPadrao                      ' EMPRESA SAÍDA - EPP MICROEMPRESA
                        If EppNacional = True Then Ipi = 0: Icms = 0                                         ' EMPRESA SAÍDA - EPP SIMPLES NACIONAL
                    End If
                    '********************************************************************************************************************
                    OkMe = False
                    For A = 1 To CpoMeQtd
                        If Right(TxtCfop, 3) = Left(CfopME(A), 3) Then OkMe = True: Exit For
                    Next A
                    If ((MicroEmpresa = True Or FisJur = True) And VendaMe = "X" And TxtEntSai = "S") And OkMe = False Then
                        UfDes = Right(LblDestinatarioDescricao, 2)
                        Aliq = 7: If UfDes = "SP" Then Aliq = 18
                        If UfDes = "ES" Or UfDes = "MG" Or UfDes = "RJ" Or UfDes = "PR" Or UfDes = "RS" Or UfDes = "SC" Then Aliq = 12
                        '********************************************************************************************************************
                        If Not ((Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949")) Then
                            If AliquotaPadrao <> 0 And Aliq <> 0 Then Aliq = AliquotaPadrao                  ' EMPRESA SAÍDA - EPP MICROEMPRESA
                        End If
                        '********************************************************************************************************************
                        If TxtDescontoItem = "X" Then
                           BasedeCalculoIcms = TblConsProdutoItem("Total") - TblConsProdutoItem("Desconto")
                        Else
                           BasedeCalculoIcms = TblConsProdutoItem("Total")
                        End If
                        Reducao = 0
                        Icms = Aliq
                    Else
                        '********************************************************************************************************************
                        If Not ((Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949")) Then
                            If AliquotaPadrao <> 0 And Icms <> 0 Then Icms = AliquotaPadrao                  ' EMPRESA SAÍDA - EPP MICROEMPRESA
                        End If
                        '********************************************************************************************************************
                        BasedeCalculoIcms = (TblConsProdutoItem("BaseIcms") - TblConsProdutoItem("Desconto"))
                        Reducao = 100 - TblConsDecreto("IcmsBase")
                    End If
                    '********************************************************************************************************************
                    '                                IPI
                    '********************************************************************************************************************
                     BasedeCalculoIpi = TblConsProdutoItem("BaseIpi")
                    '********************************************************************************************************************
                Else
                    If TblConsProdutoItem("Produto") = "00000-0" Then
                        MsgBox "Chave Decreto : " + ChaveDecr + "  Não Cadastrado !!!" + Chr(13) + Chr(13) + "Informe o Decreto padrão no Tipo de Movimento : " + TxtTipoMovimento, vbCritical, "Atenção ! ! !"
                    Else
                        MsgBox "Chave : " + ChaveDecr + Chr(13) + Chr(13) + "Não Cadastrado !!!" + Chr(13) + Chr(13) + "Produto : " + TblConsProdutoItem("Produto"), vbCritical, "Atenção ! ! !"
                    End If
                    GoTo 1100
                End If
                Okk = False
                '********************************************************************************************************************
                If Not (Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949" Or ((Right(TxtCfop, 3) = "101" Or Right(TxtCfop, 3) = "910") And LogPauta = "X")) Then
                    If EppNacional = True Then Ipi = 0: Icms = 0                                                                     ' EMPRESA SAÍDA - EPP SIMPLES NACIONAL
                End If
                '********************************************************************************************************************
                If TblConsProdutoItem("Ipi") <> Ipi Then Okk = True: OkkBase = True
                If TblConsProdutoItem("Icms") <> Icms Then Okk = True: OkkBase = True
                If IsNull(TblConsProdutoItem("BaseIcms")) Then Okk = True: OkkBase = True
                If TblConsProdutoItem("BaseIcms") <> BasedeCalculoIcms Then Okk = True: OkkBase = True
                If IsNull(TblConsProdutoItem("BaseIpi")) Then Okk = True: OkkBase = True
                If TblConsProdutoItem("BaseIpi") <> BasedeCalculoIpi Then Okk = True: OkkBase = True
                If IsNull(TblConsProdutoItem("Reducao")) Then Okk = True: OkkBase = True
                If TblConsProdutoItem("Reducao") <> Reducao Then Okk = True: OkkBase = True
                If Okk = True Then
                    SQL = "UPDATE  VendaPedidoItemTmp SET "
                    SQL = SQL + " Ipi = " + MSqlNum(Ipi) + ", "
                    SQL = SQL + " Icms = " + MSqlNum(Icms) + ", "
                    SQL = SQL + " BaseIcms = " + MSqlNum(BasedeCalculoIcms) + ", "
                    SQL = SQL + " BaseIpi = " + MSqlNum(BasedeCalculoIpi) + ", "
                    SQL = SQL + " Reducao = " + MSqlNum(Reducao)
                    SQL = SQL + " WHERE "
                    SQL = SQL + " Produto = " + MSqlStr(TblConsProdutoItem("Produto"))
                    AbreTabela.SqlSELECT (SQL)
                End If
                '********************************************************************************************************************
                Aliq = PFormat(Icms, "##.##")
                CfopBase = Cfop
                If TipoSTrib = "ST" And Right(CfopBase, 3) = "152" Then CfopBase = Left(CfopBase, 1) + "409"
                If TipoSTrib = "ST" And Right(CfopBase, 3) = "202" Then CfopBase = Left(CfopBase, 1) + "411"
                TipoTributario = TblConsDecreto("IcmsSituacao")
                TipoTributarioIpi = TblConsDecreto("IpiSituacao")
                OkMe = False
                For A = 1 To CpoMeQtd
                    If Right(TxtCfop, 3) = Left(CfopME(A), 3) Then OkMe = True: Exit For
                Next A
                If ((MicroEmpresa = True Or FisJur = True) And VendaMe = "X" And TxtEntSai = "S") And OkMe = False Then TipoTributario = "TR"
                '********************************************************************************************************************
                If Not (Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949") Then
                    If EppNacional = True Then TipoTributario = "IS"                               ' EMPRESA SAÍDA - EPP SIMPLES NACIONAL
                 End If
                '********************************************************************************************************************
                If MVal(Reducao) > 0 And MVal(Reducao) < 100 And Left(TipoTributario, 1) <> "R" Then TipoTributario = "RI"
                '********************************************************************************************************************
                'TIPO VINCULADO
                '********************************************************************************************************************
                Situacao = TipoTributario
                If TipoTributario = "RI" Then Situacao = "TR"
                If TipoTributario = "RO" Then Situacao = "TR"
                If TipoTributario = "DF" Then Situacao = "TR"
                If TipoTributario = "TS" Then Situacao = "TR"
                '********************************************************************************************************************
                SQL = "SELECT Codigo FROM CadTipoMovimento "
                SQL = SQL + " WHERE Vinculo <> Codigo"
                SQL = SQL + " AND   Vinculo = " + MSqlStr(TxtTipoMovimento)
                SQL = SQL + " AND   Situacao = " + MSqlStr(Situacao)
                SQL = SQL + " AND "
                If Left(TxtCfop, 1) <> "5" Then
                    SQL = SQL + " SituacaoFe IS NOT  NULL"
                Else
                    SQL = SQL + " SituacaoFe IS NULL"
                End If
                Set TblConsTipoMovimento = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsTipoMovimento.EOF) Then
                    TipoMovimento = TblConsTipoMovimento("Codigo")
                Else
                    TipoMovimento = TxtTipoMovimento
                End If
                Set TblConsTipoMovimento = Nothing
                '********************************************************************************************************************
                If MVal(TipoMovimentoDefault) <> 0 Then
                    TipoMovimento = TipoMovimentoDefault
                End If
                '********************************************************************************************************************
                ChBase = TxtTipoMovimento + " " + CfopBase + Aliq + " " + ChaveDecr + " " + TipoTributario
                For A = 1 To 199
                    If Chave(A) = TipoMovimento + " " + CfopBase + Aliq + " " + ChaveDecr + " " + TipoTributario Then GoTo 1000
                    If Chave(A) = "" Then Exit For
                Next A
                Chave(A) = TipoMovimento + " " + CfopBase + Aliq + " " + ChaveDecr + " " + TipoTributario
1000
                ChavePos = A
                '********************************************************************************************************************
                If TblConsProdutoItem("BaseIcms") > MaxDesc Then
                   MaxDesc = TblConsProdutoItem("BaseIcms")
                   AlqDesc = Aliq
                   PosDesc = ChavePos
                   If TipoTributario = "ST" Then
                      PosDescSt = ChavePos
                   End If
                 End If
                '********************************************************************************************************************
                If TblConsProdutoItem("Total") > MaxDescTot Then
                   MaxDesctTot = TblConsProdutoItem("Total")
                   AlqDescTot = Aliq
                   PosDescTot = ChavePos
                   If TipoTributario = "ST" Then
                      PosDescStTot = ChavePos
                   End If
                 End If
                '********************************************************************************************************************
                BaseContabil(ChavePos) = BaseContabil(ChavePos) + MVal(Int((TblConsProdutoItem("Total") - TblConsProdutoItem("Desconto")) * PerDesc * 100 + 0.5)) / 100
                '********************************************************************************************************************
                If TipoTributario = "TS" Then
                    SQL = "SELECT IcmsAliquota AS AliqIcmsPauta,IcmsOutras AS AliqIcmsOutras FROM LivDepartamento WHERE Chave = " + MSqlStr(Mid(ChaveDecr, 1, 5) + UCase("SP-5") + Mid(ChaveDecr, 10))
                    Set TblConsIcmsPauta = AbreTabela.SqlSELECT(SQL)
                    If TblConsIcmsPauta.EOF Then
                        Set TblConsIcmsPauta = Nothing
                        MsgBox UCase("          Chave : " + Mid(ChaveDecr, 1, 5) + UCase("SP-5") + Mid(ChaveDecr, 10) + Chr(13) + Chr(13) + "Não Cadastrada para Subst.Trib. !!!" + Chr(13) + Chr(13) + "        Produto : " + TblConsProdutoItem("Produto")), vbCritical, "Atenção ! ! !"
                        AliqIcmsPauta = 0
                    Else
                        AliqIcmsPauta = TblConsIcmsPauta("AliqIcmsPauta")
                    End If
                    Set TblConsIcmsPauta = Nothing
                    '********************************************************************************************************************
                    BaseUnitIcms = TblConsProdutoItem("Quantidade") * MVal(MLeft(Vinculo_Pauta(TblConsProdutoItem("Produto"), TxtDataPedido, Right(LblDestinatarioDescricao, 2)), "ICMS"))
                    IcmsStVlr = BaseUnitIcms * MVal(AliqIcmsPauta) / 100
                    IcmsStLiq = IcmsStVlr - (MVal(TblConsProdutoItem("BaseIcms") * 18) / 100)
                    BaseUnitIcms = Round(BaseUnitIcms, 2)
                    '********************************************************************************************************************
                    IcmsStVlr = Round(IcmsStVlr, 2)
                    IcmsStLiq = Round(IcmsStLiq, 2)
                    BaseSt(ChavePos) = BaseSt(ChavePos) + BaseUnitIcms
                    IcmsStValor(ChavePos) = IcmsStValor(ChavePos) + IcmsStVlr
                    '********************************************************************************************************************
                    SQL = "UPDATE VendaPedidoItemTmp SET " + Chr(13)
                    SQL = SQL + " BaseSt = " + MSqlNum(BaseUnitIcms) + "," + Chr(13)
                    SQL = SQL + " ValorSt = " + MSqlNum(IcmsStLiq) + Chr(13)
                    SQL = SQL + " WHERE Produto = " + MSqlStr(TblConsProdutoItem("Produto"))
                    AbreTabela.SqlSELECT (SQL)
                    '********************************************************************************************************************
                End If
                If TipoTributario = "ST" Then
                    BaseUnitIcms = Round(MVal(TblConsProdutoItem("BaseSt")), 2)
                    IcmsStLiq = Round(MVal(TblConsProdutoItem("ValorSt")), 2)
                    BaseSt(ChavePos) = BaseSt(ChavePos) + BaseUnitIcms
                    '********************************************************************************************************************
                End If
                If Not (TipoTributario = "TS" Or TipoTributario = "ST") Then
                    SQL = "UPDATE VendaPedidoItemTmp SET " + Chr(13)
                    SQL = SQL + " BaseSt = " + MSqlNum(0) + "," + Chr(13)
                    SQL = SQL + " ValorSt = " + MSqlNum(0) + Chr(13)
                    SQL = SQL + " WHERE Produto = " + MSqlStr(TblConsProdutoItem("Produto"))
                    AbreTabela.SqlSELECT (SQL)
                End If
                IcmsBase(ChavePos) = IcmsBase(ChavePos) + Round(BasedeCalculoIcms * PerDesc, 2)
                IcmsValor(ChavePos) = IcmsValor(ChavePos) + Round(BasedeCalculoIcms * PerDesc, 2)
                DifDesc = DifDesc - (TblConsProdutoItem("Total") - MVal(Int((TblConsProdutoItem("Total") - TblConsProdutoItem("Desconto")) * PerDesc * 100 + 0.5)) / 100)
                '********************************************************************************************************************
                '   DEVOLUÇÃO
                '********************************************************************************************************************
                If Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949" Then
                   IpiValor(ChavePos) = IpiValor(ChavePos) + Round(TblConsProdutoItem("BaseIpi") * PerDesc * TblConsProdutoItem("Ipi") / 100, 2)
                End If
                '********************************************************************************************************************
                '   CREDITO DE IPI
                '********************************************************************************************************************
                If TipoOracle = "INDUSTRIA" And TipoTributarioIpi = "TR" Then
                   IpiValor(ChavePos) = IpiValor(ChavePos) + Round(TblConsProdutoItem("BaseIpi") * PerDesc * TblConsProdutoItem("Ipi") / 100, 2)
                End If
                '********************************************************************************************************************
        
1100
                Set TblConsDecreto = Nothing
                Set TblConsLivSTributaria = Nothing
                Set TblConsProduto = Nothing
                '********************************************************************************************************************
                TblConsProdutoItem.MoveNext
            Wend
        End If
        Set TblConsProdutoItem = Nothing
        '****************************************************************************************************************************
        SQL = "UPDATE VendaPedidoItemTmp SET " + Chr(13)
        SQL = SQL + " BaseIpi = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " Ipi = " + MSqlNum(0) + Chr(13)
        SQL = SQL + " WHERE ValorIpi = " + MSqlNum(0)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        If MVal(DifDesc) <> 0 Then
            If PosDesc = 0 Then
               PosDesc = PosDescTot
            End If
            If BaseContabil(PosDesc) > DifDesc Then BaseContabil(PosDesc) = BaseContabil(PosDesc) - DifDesc
            If BaseSt(PosDesc) > DifDesc Then BaseSt(PosDescSt) = BaseSt(PosDescSt) - DifDesc
            If IcmsBase(PosDesc) > DifDesc Then IcmsBase(PosDesc) = IcmsBase(PosDesc) - DifDesc
            If IcmsValor(PosDesc) > (DifDesc * AlqDesc) / 100 Then IcmsValor(PosDesc) = IcmsValor(PosDesc) - (DifDesc * AlqDesc) / 100
        End If
        '****************************************************************************************************************************
        If OkkBase = True Then
            DisplayProduto
        End If
        '****************************************************************************************************************************
        TotalContabil = MVal(TxtValorContabil) - MVal(TxtVrServicos)
        '****************************************************************************************************************************
        If OkkProduto = False And TotalContabil <> 0 Then
            SQL = "SELECT Decreto FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
            Set TblConsDec = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblConsDec("Decreto"))) Then
                ChaveDecr = TblConsDec("Decreto") + "-" + Right(LblDestinatarioDescricao, 2) + "-" + TxtCfop
            End If
            Set TblConsDec = Nothing
            '************************************************************************************************************************
            SQL = "SELECT * FROM LivDepartamento WHERE Chave = " + MSqlStr(ChaveDecr)
            Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsDecreto.EOF) Then
                Aliq = PFormat(TblConsDecreto("IcmsAliquota"), "##.##")
                TipoTributario = TblConsDecreto("IcmsSituacao")
                If (MicroEmpresa = True Or FisJur = True) And VendaMe = "X" And TxtEntSai = "S" Then TipoTributario = "TR"
                '********************************************************************************************************************
                If Not ((Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949")) Then
                    If EppNacional = True Then TipoTributario = "IS"                                                                 ' EMPRESA SAÍDA - EPP SIMPLES NACIONAL
                End If
                '********************************************************************************************************************
                Chave(0) = TxtTipoMovimento + " " + TxtCfop + Aliq + " " + ChaveDecr + " " + TipoTributario
                '********************************************************************************************************************
                If TipoTributario = "TR" Then BaseContabil(0) = TotalContabil: IcmsBase(0) = TotalContabil
                If TipoTributario = "IS" Then BaseContabil(0) = TotalContabil
                If TipoTributario = "OU" Then BaseContabil(0) = TotalContabil
            End If
        End If
        '****************************************************************************************************************************
        TotalValorIcmsOrgPublico = 0
        TotalBaseIcms = 0
        TotalValorIcms = 0
        TotalBaseIcmsOrgPublico = 0
        For A = 0 To 200
            If Chave(A) <> "" Then
                TotalBaseIcms = TotalBaseIcms + IcmsBase(A)
                TotalValorIcms = TotalValorIcms + IcmsValor(A)
                'If TipoMovimento <> 810 Then
                Aliquota = Val(Mid(Chave(A), 9, 5))
                'End If
                Decreto = Mid(Chave(A), 15, 4)
                Cfop = Mid(Chave(A), 5, 4)
                Tipo = Mid(Chave(A), 28, 2)
                TipoMovimento = Mid(Chave(A), 1, 3)
                '********************************************************************************************************************
                VrIcmsBase = 0
                VrIcmsStBase = 0
                VrIcmsSt = 0
                VrIcmsIsento = 0
                VrIcmsOutras = 0
                VrIpiBase = 0
                VrIpiIsento = 0
                If TipoOracle = "INDUSTRIA" Or ((TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And (Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949")) Then
                    SQL = "SELECT * FROM LivDepartamento WHERE Chave = " + MSqlStr(Mid(Chave(A), 15, 12))
                    Set TblConsDecretoIpi = AbreTabela.SqlSELECT(SQL)
                    TipoTributarioIpi = TblConsDecretoIpi("IpiSituacao")
                    Set TblConsDecretoIpi = Nothing
                    If TipoTributarioIpi = "TR" Then VrIpiBase = VrIpiBase + BaseContabil(A)
                    If TipoTributarioIpi = "IS" Then VrIpiIsento = VrIpiIsento + BaseContabil(A)
                    If TipoTributarioIpi = "OU" Then VrIpiOutras = VrIpiOutras + BaseContabil(A)
                End If
                VrIpiCredito = 0
                If Tipo = "ST" And Not (Right(Cfop, 3) = "201" Or Right(Cfop, 3) = "202") Then
                    VrIcmsSt = BaseSt(A)
                    VrIcmsOutras = BaseContabil(A) + PFormat(TxtIcmsSt, "999999999999#,##") + PFormat(TxtIcmsDevSt, "999999999999#,##")
                    TotalBaseCalculoST = TotalBaseCalculoST + BaseContabil(A)
                End If
                If Tipo = "TS" And (Right(TxtCfop, 3) = "101" Or Right(TxtCfop, 3) = "910") Then
                    VrIcmsStBase = IcmsStValor(A)
                    VrIcmsSt = BaseSt(A)
                    If TipoOracle = "INDUSTRIA" Or TipoOracle = "TRANSFORMACAO" Then
                       VrIcmsOutras = 0
                    Else
                       VrIcmsOutras = BaseContabil(A)
                    End If
                
                    TotalBaseCalculoST = TotalBaseCalculoST + BaseContabil(A)
                    TotalCalculoST = TotalCalculoST + IcmsStValor(A)
                End If
                If Tipo = "RI" Then
                    VrIcmsIsento = BaseContabil(A) - IcmsBase(A)
                End If
                If Tipo = "DF" Then
                    VrIcmsOutras = BaseContabil(A) - IcmsBase(A)
                End If
                VrIcmsBase = IcmsBase(A)
                If Aliquota = 0 And Tipo <> "ST" And Tipo <> "DF" Then VrIcmsIsento = IcmsBase(A)
                If Tipo = "IS" Then
                    VrIcmsIsento = BaseContabil(A)
                    VrIcmsBase = 0
                End If
                If Tipo = "OU" Then
                    VrIcmsOutras = BaseContabil(A)
                    VrIcmsBase = 0
                End If
                '********************************************************************************************************************
                VrIcmsBase = Round(VrIcmsBase, 2)
                VrIcmsIsento = Round(VrIcmsIsento, 2)
                VrIcmsOutras = Round(VrIcmsOutras, 2)
                '********************************************************************************************************************
                TotalContabil = MVal(VrIcmsBase) - MVal(VrIcmsIsento) - MVal(VrIcmsOutras)
                TotalContabil = Round(TotalContabil, 2)
                If TotalContabil < 0.1 And OrgaoPublico = False Then
                    If VrIcmsBase > 0 And TotalContabil > 0 Then
                        VrIcmsBase = VrIcmsBase + TotalContabil
                        TotalContabil = 0
                    End If
                    If VrIcmsOutras > 0 And TotalContabil > 0 Then
                        VrIcmsOutras = VrIcmsOutras + TotalContabil
                        TotalContabil = 0
                    End If
                    If VrIcmsIsento > 0 And TotalContabil > 0 Then
                        VrIcmsIsento = VrIcmsIsento + TotalContabil
                        TotalContabil = 0
                    End If
                Else
                    TotalContabil = MVal(VrIcmsBase) + MVal(VrIcmsIsento) + MVal(VrIcmsOutras)
                End If
                '********************************************************************************************************************
                TotalIcms = TotalIcms + Int(VrIcmsBase * Aliquota + 0.5) / 100
                TotalBaseCalculoIcms = TotalBaseCalculoIcms + VrIcmsBase
                '********************************************************************************************************************
                If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Or TipoOracle = "COMERCIO" Then
                    If TxtEntSai = "S" Then
                        VrIpiBase = 0
                        VrIpiIsento = 0
                        VrIpiOutras = 0
                        VrIpiCredito = MVal(TxtIpi)
                    End If
                End If
                '********************************************************************************************************************
                '   DEVOLUÇÃO
                '********************************************************************************************************************
                If Mid(TxtCfop, 2) = "411" Or Mid(TxtCfop, 2) = "202" Or TxtCfop = "1102" Or Mid(TxtCfop, 2) = "949" Then
                   VrIpiCredito = IpiValor(A)
                End If
                '********************************************************************************************************************
                '   CREDITO DE IPI
                '********************************************************************************************************************
                If TipoOracle = "INDUSTRIA" And TipoTributarioIpi = "TR" Then
                    VrIpiCredito = IpiValor(A)
                End If
                '********************************************************************************************************************************
                If OrgaoPublico = True And Not (Tipo = "TS" Or Tipo = "ST") Then
                    TotalBaseIcmsOrgPublico = TotalBaseIcmsOrgPublico + VrIcmsBase
                    TotalValorIcmsOrgPublico = TotalValorIcmsOrgPublico + Int(VrIcmsBase * Aliquota + 0.5) / 100
                    VrIcmsOutras = VrIcmsBase - Int(VrIcmsBase * Aliquota + 0.5) / 100
                    VrIcmsBase = 0
                    VrIcmsSt = 0
                    If Not (Tipo = "IS" Or Tipo = "RI") Then VrIcmsIsento = 0
                    VrIpiBase = 0
                    VrIpiIsento = 0
                    Aliquota = 0
                End If
               '********************************************************************************************************************
               If Right(TxtCfop, 3) = "102" Then
                  VrIcmsSt = 0
               End If
               '********************************************************************************************************************
               If TipoDestinatario = "20" Then
                  VrIcmsSt = 0
               End If
               
               '********************************************************************************************************************
                If (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And TxtTipoMovimento = "001" Then
                    If EmpresaUF = Right(LblDestinatarioDescricao, 2) Then
                       CfopBase = "5929"
                    Else
                       CfopBase = "6929"
                    End If
                Else
                   CfopBase = Cfop
                End If
                '***********************************************************************************************************
                
                SQL = " SELECT Registro FROM VendaPedidoFiscaisTmp" + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
                SQL = SQL + " AND   TipoMovimento = " + MSqlStr(TipoMovimento) + Chr(13)
                SQL = SQL + " AND   Cfop = " + MSqlStr(CfopBase) + Chr(13)
                'SQL = SQL + " AND   Aliquota = " + MSqlNum(Aliq) + Chr(13)
                SQL = SQL + " AND   Decreto = " + MSqlStr(Decreto)
                Set TblConsoK = AbreTabela.SqlSELECT(SQL)
                'ALTEREI AQUI
                If TblConsoK.EOF Then
                        SQL = "INSERT INTO VendaPedidoFiscaisTmp (" + Chr(13)
                        SQL = SQL + "Registro," + Chr(13)
                        SQL = SQL + "TipoMovimento," + Chr(13)
                        SQL = SQL + "Cfop," + Chr(13)
                        SQL = SQL + "Aliquota," + Chr(13)
                        SQL = SQL + "Decreto," + Chr(13)
                        SQL = SQL + "IcmsBase," + Chr(13)
                        SQL = SQL + "IcmsSt," + Chr(13)
                        SQL = SQL + "IcmsIsento," + Chr(13)
                        SQL = SQL + "IcmsOutras," + Chr(13)
                        SQL = SQL + "IpiBase," + Chr(13)
                        SQL = SQL + "IpiIsento," + Chr(13)
                        SQL = SQL + "IpiOutras," + Chr(13)
                        SQL = SQL + "IpiCredito )" + Chr(13)
                        SQL = SQL + "Values (" + Chr(13)
                        SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)
                        SQL = SQL + MSqlStr(TipoMovimento) + "," + Chr(13)
                        SQL = SQL + MSqlStr(CfopBase) + "," + Chr(13)
                        If Right(Cfop, 3) = 411 Or Tipo = "IS" Then
                            SQL = SQL + MSqlNum(0) + "," + Chr(13)
                        Else
                            SQL = SQL + MSqlNum(Aliquota) + "," + Chr(13)
                        End If
                        'SQL = SQL + MSqlNum(Aliquota) + "," + Chr(13)
                        SQL = SQL + MSqlStr(Decreto) + "," + Chr(13)
                        If Right(Cfop, 3) = 411 Then
                            SQL = SQL + MSqlNum(0) + "," + Chr(13)
                        Else
                            SQL = SQL + MSqlNum(VrIcmsBase) + "," + Chr(13)
                        End If
                        If Right(Cfop, 3) = 411 Then
                            SQL = SQL + MSqlNum(0) + "," + Chr(13)
                        Else
                            SQL = SQL + MSqlNum(VrIcmsSt) + "," + Chr(13)
                        End If
                        
                        'SQL = SQL + MSqlNum(VrIcmsBase) + "," + Chr(13)
                        'SQL = SQL + MSqlNum(VrIcmsSt) + "," + Chr(13)
                        SQL = SQL + MSqlNum(VrIcmsIsento) + "," + Chr(13)
                        SQL = SQL + MSqlNum(VrIcmsOutras) + "," + Chr(13)
                        SQL = SQL + MSqlNum(VrIpiBase) + "," + Chr(13)
                        SQL = SQL + MSqlNum(VrIpiIsento) + "," + Chr(13)
                        SQL = SQL + MSqlNum(VrIpiOutras) + "," + Chr(13)
                        SQL = SQL + MSqlNum(VrIpiCredito) + ")"
                        AbreTabela.SqlSELECT (SQL)
                Else
                        SQL = " UPDATE VendaPedidoFiscaisTmp SET " + Chr(13)
                        SQL = SQL + " IcmsBase=IcmsBase+" + MSqlNum(VrIcmsBase) + "," + Chr(13)
                        SQL = SQL + " IcmsSt=IcmsSt+" + MSqlNum(VrIcmsSt) + "," + Chr(13) '+ MSqlNum(VrIcmsSt) + "," + Chr(13)
                        SQL = SQL + " IcmsIsento=IcmsIsento+" + MSqlNum(VrIcmsIsento) + "," + Chr(13)
                        SQL = SQL + " IcmsOutras=IcmsOutras+" + MSqlNum(VrIcmsOutras) + "," + Chr(13)
                        SQL = SQL + " IpiBase=IpiBase+" + MSqlNum(VrIpiBase) + "," + Chr(13)
                        SQL = SQL + " IpiIsento=IpiIsento+" + MSqlNum(VrIpiIsento) + "," + Chr(13)
                        SQL = SQL + " IpiOutras=IpiOutras+" + MSqlNum(VrIpiOutras) + "," + Chr(13)
                        SQL = SQL + " IpiCredito=IpiCredito+" + MSqlNum(VrIpiCredito) + Chr(13)
                        SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
                        SQL = SQL + " AND   TipoMovimento = " + MSqlStr(TipoMovimento) + Chr(13)
                        SQL = SQL + " AND   Cfop = " + MSqlStr(CfopBase) + Chr(13)
                        SQL = SQL + " AND   Aliquota = " + MSqlNum(Aliquota) + Chr(13)
                        SQL = SQL + " AND   Decreto = " + MSqlStr(Decreto)
                        AbreTabela.SqlSELECT (SQL)
                End If
            End If
        Next A
        '****************************************************************************************************************************
        '*************** PRESTAÇÃO DE SERVIÇOS **************************************************************************************
        '****************************************************************************************************************************
        If MVal(TxtVrServicos) > 0 Then
            '****************************************************************************************************************************
            TotalContabil = MVal(TxtValorContabil) + MVal(TxtVrServicos)
            '****************************************************************************************************************************
            SQL = "INSERT INTO VendaPedidoFiscaisTmp (" + Chr(13)
            SQL = SQL + "Registro," + Chr(13)
            SQL = SQL + "TipoMovimento," + Chr(13)
            SQL = SQL + "Cfop," + Chr(13)
            SQL = SQL + "Aliquota," + Chr(13)
            SQL = SQL + "Decreto," + Chr(13)
            SQL = SQL + "IcmsBase," + Chr(13)
            SQL = SQL + "IcmsSt," + Chr(13)
            SQL = SQL + "IcmsIsento," + Chr(13)
            SQL = SQL + "IcmsOutras," + Chr(13)
            SQL = SQL + "IpiBase," + Chr(13)
            SQL = SQL + "IpiIsento," + Chr(13)
            SQL = SQL + "IpiOutras," + Chr(13)
            SQL = SQL + "IpiCredito )" + Chr(13)
            SQL = SQL + "Values (" + Chr(13)
            SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)
            SQL = SQL + MSqlStr(TxtTipoMovimento) + "," + Chr(13)
            SQL = SQL + MSqlStr("5933") + "," + Chr(13)
            SQL = SQL + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + MSqlStr("0000") + "," + Chr(13)
            SQL = SQL + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + MSqlNum(MVal(TxtVrServicos)) + "," + Chr(13)
            SQL = SQL + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + MSqlNum(0) + ")"
            AbreTabela.SqlSELECT (SQL)
        End If
        '****************************************************************************************************************************
        '*************** DEVOLUÇÃO SOMAR O VALOR DO ST EM OUTROS ********************************************************************
        '****************************************************************************************************************************
        If Tipo = "ST" And Not (Right(Cfop, 3) = "201" Or Right(Cfop, 3) = "202") Then
            SQL = " SELECT MAX(ROWID) FROM VendaPedidoFiscaisTmp WHERE IcmsSt <> 0"
            Set TblConsVrSt = AbreTabela.SqlSELECT(SQL)
            '****************************************************************************************************************************
            SQL = " UPDATE VendaPedidoFiscaisTmp SET " + Chr(13)
            SQL = SQL + " IcmsOutras = IcmsOutras + " + MSqlNum(TxtIcmsSt) + MSqlNum(TxtIcmsDevSt) + Chr(13)
            SQL = SQL + " WHERE ROWID = " + MSqlStr(TblConsVrSt(0))
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            Set TblConsVrSt = Nothing
        End If
        '****************************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.TipoMovimento " + DBGridFiscais.Columns(0).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.Cfop " + DBGridFiscais.Columns(1).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.Aliquota " + DBGridFiscais.Columns(2).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.Decreto " + DBGridFiscais.Columns(3).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IcmsBase " + DBGridFiscais.Columns(4).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IcmsSt AS " + DBGridFiscais.Columns(5).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IcmsIsento AS " + DBGridFiscais.Columns(6).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IcmsOutras AS " + DBGridFiscais.Columns(7).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IpiBase AS " + DBGridFiscais.Columns(8).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IpiIsento AS " + DBGridFiscais.Columns(9).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IpiOutras AS " + DBGridFiscais.Columns(10).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IpiCredito AS " + DBGridFiscais.Columns(11).DataField + ", " + Chr(13)
        SQL = SQL + " DECODE (ROWNUM,1,VendaPedidoFiscaisTmp.IcmsBase + VendaPedidoFiscaisTmp.IcmsIsento + VendaPedidoFiscaisTmp.IcmsOutras + VendaPedidoFiscaisTmp.IpiCredito + " + MSqlNum(TxtIcmsSt) + ",VendaPedidoFiscaisTmp.IcmsBase + VendaPedidoFiscaisTmp.IcmsIsento + VendaPedidoFiscaisTmp.IcmsOutras + VendaPedidoFiscaisTmp.IpiCredito) AS " + DBGridFiscais.Columns(12).DataField + ", " + Chr(13)
        SQL = SQL + " DECODE (ROWNUM,1," + Replace(TxtIcmsSt, ",", ".") + ",0) AS " + DBGridFiscais.Columns(13).DataField + "," + Chr(13)
        SQL = SQL + " ROUND(VendaPedidoFiscaisTmp.IcmsBase * VendaPedidoFiscaisTmp.Aliquota / 100 , 2) AS " + DBGridFiscais.Columns(14).DataField + " " + Chr(13)
        SQL = SQL + " FROM  VendaPedidoFiscaisTmp  " + Chr(13)
        SQL = SQL + " ORDER BY VendaPedidoFiscaisTmp.Aliquota "
        '****************************************************************************************************************************
        On Error Resume Next
        TblGridVendaPedidoFiscais.Close
        TblGridVendaPedidoFiscais.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridFiscais.DataSource = TblGridVendaPedidoFiscais
        If Not (TblGridVendaPedidoFiscais.EOF) Then TblGridVendaPedidoFiscais.MoveLast
        On Error GoTo 0
        '****************************************************************************************************************************
    End If
10000
    If TxtContabilCalcular = "" Then Exit Sub
    '********************************************************************************************************************************
    If TipoSTrib = "ST" And TipoMovimento = 810 Then
        TxtIcms = PFormat(VlTotalIcms, "999999999999#,##")
        TxtBaseIcms = PFormat(VlTotalBaseIcms, "999999999999#,##")
    Else
        SQL = " SELECT SUM(ROUND(IcmsBase * Aliquota / 100 , 2)) AS TotalIcms , SUM(IcmsBase) AS TotalBaseCalculoIcms , SUM(IcmsSt) AS TotalBaseCalculoST  " + Chr(13)
        SQL = SQL + " FROM  VendaPedidoFiscaisTmp  " + Chr(13)
        Set TblConsTotal = AbreTabela.SqlSELECT(SQL)
        '********************************************************************************************************************************
        
        TotalIcms = 0:
        If Not (IsNull(TblConsTotal("TotalIcms"))) Then
            TotalIcms = TblConsTotal("TotalIcms") + PFormat(VlTotalIcms, "999999999999#,##")
            TxtIcms = PFormat(TotalIcms, "999999999999#,##")
        End If
        TotalBaseCalculoIcms = 0:
        If Not (IsNull(TblConsTotal("TotalBaseCalculoIcms"))) Then
            TotalBaseCalculoIcms = TblConsTotal("TotalBaseCalculoIcms") + PFormat(VlTotalBaseIcms, "999999999999#,##")
            TxtBaseIcms = PFormat(TotalBaseCalculoIcms, "999999999999#,##")
        End If
        TotalBaseCalculoST = 0
        If Not (IsNull(TblConsTotal("TotalBaseCalculoST")) And Right(TxtCfop, 3) = "102") Then
        TotalBaseCalculoST = MVal(TblConsTotal("TotalBaseCalculoST"))
    End If
    End If
    
    '********************************************************************************************************************************
    If TipoDestinatario <> "20" And TipoOracle = "VAREJO" And Mid(TxtCfop, 1, 1) >= "5" And Right(TxtCfop, 3) <> "202" Then
        TotalIcmsST = 0
        TxtIcmsSt = PFormat(TotalIcmsST, "999999999999#,##") + PFormat(TotalIcmsDevSt, "999999999999#,##")
    End If
    '********************************************************************************************************************************
    '*************** DEVOLUÇÃO A DISTRIBUIDORES *************************************************************************************
    '********************************************************************************************************************************
     If TipoDestinatario = "20" And (Right(TxtCfop, 3) = "202" Or Right(TxtCfop, 3) = "405" Or Right(TxtCfop, 3) = "656") Then
        TotalIcmsST = 0
        BaseIcmsDevSt = 0
        TxtIcmsSt = "0,00"
        TxtIcmsDevSt = "0,00"
        TxtBaseIcmsDevSt = "0,00"
     End If
    '********************************************************************************************************************************
    If OrgaoPublico = True Then
        TxtBaseIcms = TotalBaseIcmsOrgPublico
        TxtIcms = TotalValorIcmsOrgPublico
        TxtOutrosDescontos = TotalValorIcmsOrgPublico
        TxtBaseIcms = PFormat(TxtBaseIcms, "999999999999#,##")
        MascTip = "999999999999#,##": MascCpo = TxtIcms: Mascara: TxtIcms = MascRet
        MascTip = "999999999999#,##": MascCpo = TxtOutrosDescontos: Mascara: TxtOutrosDescontos = MascRet
    End If
    '********************************************************************************************************************************
    'NOTA FISCAL DE REMESSA
    '********************************************************************************************************************************
    If Right(TxtCfop, 3) = "904" Then
        SQL = " UPDATE VendaPedidoFiscaisTmp SET " + Chr(13)
        SQL = SQL + " IcmsOutras = IcmsBase + IcmsIsento"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " UPDATE VendaPedidoFiscaisTmp SET " + Chr(13)
        SQL = SQL + " Aliquota = " + MSqlNum(0) + " , " + Chr(13)
        'SQL = SQL + " IcmsOutras = " + m_sqlnum(TxtValorContabil) + " , " + Chr(13)
        SQL = SQL + " IcmsBase = " + MSqlStr("0") + ",  " + Chr(13)
        SQL = SQL + " IcmsIsento = " + MSqlStr("0") + " ,  " + Chr(13)
        SQL = SQL + " IcmsSt = " + MSqlStr("0") + " , " + Chr(13)
        '****************************************************************************************************************************
        SQL = SQL + " IpiOutras = IpiBase + IpiIsento , " + Chr(13)
        SQL = SQL + " IpiBase = " + MSqlStr("0") + ",  " + Chr(13)
        SQL = SQL + " IpiIsento = " + MSqlStr("0") + "    " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.TipoMovimento " + DBGridFiscais.Columns(0).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.Cfop " + DBGridFiscais.Columns(1).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.Aliquota " + DBGridFiscais.Columns(2).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.Decreto " + DBGridFiscais.Columns(3).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IcmsBase " + DBGridFiscais.Columns(4).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IcmsSt AS " + DBGridFiscais.Columns(5).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IcmsIsento AS " + DBGridFiscais.Columns(6).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IcmsOutras AS " + DBGridFiscais.Columns(7).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IpiBase AS " + DBGridFiscais.Columns(8).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IpiIsento AS " + DBGridFiscais.Columns(9).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IpiOutras AS " + DBGridFiscais.Columns(10).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IpiCredito AS " + DBGridFiscais.Columns(11).DataField + ", " + Chr(13)
        SQL = SQL + " DECODE (ROWNUM,1,VendaPedidoFiscaisTmp.IcmsBase + VendaPedidoFiscaisTmp.IcmsIsento + VendaPedidoFiscaisTmp.IcmsOutras + VendaPedidoFiscaisTmp.IpiCredito + " + MSqlNum(TxtIcmsSt) + ",VendaPedidoFiscaisTmp.IcmsBase + VendaPedidoFiscaisTmp.IcmsIsento + VendaPedidoFiscaisTmp.IcmsOutras + VendaPedidoFiscaisTmp.IpiCredito) AS " + DBGridFiscais.Columns(12).DataField + ", " + Chr(13)
        SQL = SQL + " DECODE (ROWNUM,1," + Replace(TxtIcmsSt, ",", ".") + ",0) AS " + DBGridFiscais.Columns(13).DataField + "," + Chr(13)
        SQL = SQL + " ROUND(VendaPedidoFiscaisTmp.IcmsBase * VendaPedidoFiscaisTmp.Aliquota / 100 , 2) AS " + DBGridFiscais.Columns(14).DataField + " " + Chr(13)
        SQL = SQL + " FROM  VendaPedidoFiscaisTmp  " + Chr(13)
        SQL = SQL + " ORDER BY VendaPedidoFiscaisTmp.Aliquota "
        '****************************************************************************************************************************
        On Error Resume Next
        TblGridVendaPedidoFiscais.Close
        TblGridVendaPedidoFiscais.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridFiscais.DataSource = TblGridVendaPedidoFiscais
        If Not (TblGridVendaPedidoFiscais.EOF) Then TblGridVendaPedidoFiscais.MoveLast
        On Error GoTo 0
        '****************************************************************************************************************************
    End If
    '********************************************************************************************************************************
    'RETORNO DE INDUSTRIALIZACAO
    '********************************************************************************************************************************
    If Right(TxtCfop, 3) = "902" And TxtFiscaisCalcular = "X" Then
        SQL = " UPDATE VendaPedidoFiscaisTmp SET " + Chr(13)
        SQL = SQL + " IcmsOutras = IcmsOutras + IcmsBase + IcmsIsento , " + Chr(13)
        SQL = SQL + " IcmsBase = " + MSqlStr("0") + ",  " + Chr(13)
        SQL = SQL + " IcmsIsento = " + MSqlStr("0") + ",  " + Chr(13)
        SQL = SQL + " IpiOutras = IpiOutras+ IpiBase + IpiIsento , " + Chr(13)
        SQL = SQL + " IpiBase = " + MSqlStr("0") + ",  " + Chr(13)
        SQL = SQL + " IpiIsento = " + MSqlStr("0") + "    " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.TipoMovimento " + DBGridFiscais.Columns(0).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.Cfop " + DBGridFiscais.Columns(1).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.Aliquota " + DBGridFiscais.Columns(2).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.Decreto " + DBGridFiscais.Columns(3).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IcmsBase " + DBGridFiscais.Columns(4).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IcmsSt AS " + DBGridFiscais.Columns(5).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IcmsIsento AS " + DBGridFiscais.Columns(6).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IcmsOutras AS " + DBGridFiscais.Columns(7).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IpiBase AS " + DBGridFiscais.Columns(8).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IpiIsento AS " + DBGridFiscais.Columns(9).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IpiOutras AS " + DBGridFiscais.Columns(10).DataField + " ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscaisTmp.IpiCredito AS " + DBGridFiscais.Columns(11).DataField + ", " + Chr(13)
        SQL = SQL + " DECODE (ROWNUM,1,VendaPedidoFiscaisTmp.IcmsBase + VendaPedidoFiscaisTmp.IcmsIsento + VendaPedidoFiscaisTmp.IcmsOutras + VendaPedidoFiscaisTmp.IpiCredito + " + MSqlNum(TxtIcmsSt) + ",VendaPedidoFiscaisTmp.IcmsBase + VendaPedidoFiscaisTmp.IcmsIsento + VendaPedidoFiscaisTmp.IcmsOutras + VendaPedidoFiscaisTmp.IpiCredito) AS " + DBGridFiscais.Columns(12).DataField + ", " + Chr(13)
        SQL = SQL + " DECODE (ROWNUM,1," + Replace(TxtIcmsSt, ",", ".") + ",0) AS " + DBGridFiscais.Columns(13).DataField + "," + Chr(13)
        SQL = SQL + " ROUND(VendaPedidoFiscaisTmp.IcmsBase * VendaPedidoFiscaisTmp.Aliquota / 100 , 2) AS " + DBGridFiscais.Columns(14).DataField + " " + Chr(13)
        SQL = SQL + " FROM  VendaPedidoFiscaisTmp  " + Chr(13)
        SQL = SQL + " ORDER BY VendaPedidoFiscaisTmp.Aliquota "
        '****************************************************************************************************************************
        On Error Resume Next
        TblGridVendaPedidoFiscais.Close
        TblGridVendaPedidoFiscais.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridFiscais.DataSource = TblGridVendaPedidoFiscais
        If Not (TblGridVendaPedidoFiscais.EOF) Then TblGridVendaPedidoFiscais.MoveLast
        On Error GoTo 0
        '****************************************************************************************************************************
    End If
    '********************************************************************************************************************
    
End Sub

Private Sub CalcularPrazo()
    If IntegracaoTerceiros = True Then Exit Sub
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then Exit Sub
    '****************************************************************************************************************************
    If TxtContabilCalcular = "" Then Exit Sub
    Screen.MousePointer = vbHourglass
    SQL = " SELECT Receber FROM CadTipoMovimento  WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    ReceberOk = TblCons("Receber")
    Set TblCons = Nothing
    TxtPrazo = ""
    If ReceberOk <> "X" Then Exit Sub
    Screen.MousePointer = vbHourglass
    SQL = "SELECT Vencimento FROM VendaPedidoParcelaTmp ORDER BY Vencimento"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Parcela = 0
        While Not (TblCons.EOF)
            Parcela = Parcela + 1
            If Parcela > 1 Then
                TxtPrazo = TxtPrazo + "/"
            End If
            TxtPrazo = TxtPrazo + CStr(CDate(TblCons("Vencimento")) - CDate(TxtDataBaseFatura))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub CalcularParcela()
    TxtParcelaCalcular = Trim(TxtParcelaCalcular)
    If TxtParcelaCalcular = "" Then Exit Sub
    If IntegracaoTerceiros = True Then Exit Sub
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then Exit Sub
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    If TxtValorTotal = "" Then Exit Sub
    If TxtDataBaseFatura = "" Then TxtDataBaseFatura = TxtDataPedido
    If TxtPrazo = "" Then TxtPrazo = "0"
    If TxtDuplicataOk = "X" Then Exit Sub
    If TxtBoletoOk = "X" Then Exit Sub
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " SUM(DescontoValor) AS TotalDesconto"
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TotalDesconto = TblCons("TotalDesconto")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "DELETE VendaPedidoParcelaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Parcela = 1
    For A = 1 To Len(Trim(TxtPrazo))
        If Mid(TxtPrazo, A, 1) = "/" Then
            Parcela = Parcela + 1
        End If
    Next A
    Total = Round(MVal(TxtValorTotal), 2)
    Prazo = ""
    Ordem = 1
    ValorParcela = Total
    ValorDesconto = TotalDesconto
    For A = 1 To Len(Trim(TxtPrazo))
        If Mid(TxtPrazo, A, 1) = "/" Then
            ValorParcela = Int(Total / Parcela * 100) / 100
            ValorDesconto = Int(TotalDesconto / Parcela * 100) / 100
            GoSub Incluir
            Ordem = Ordem + 1
            Parcela = Parcela - 1
            Total = Total - ValorParcela
            TotalDesconto = TotalDesconto - ValorDesconto
            Prazo = ""
        Else
            Prazo = Prazo + Mid(TxtPrazo, A, 1)
        End If
    Next A
    ValorParcela = Total
    ValorDesconto = TotalDesconto
    GoSub Incluir
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp.Ordem AS " + DBGridParcela.Columns(0).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp.Vencimento AS " + DBGridParcela.Columns(1).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp.Valor AS " + DBGridParcela.Columns(2).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp.DescontoData AS " + DBGridParcela.Columns(3).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp.DescontoValor AS " + DBGridParcela.Columns(4).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp.Empresa AS " + DBGridParcela.Columns(5).DataField + ", " + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp.Boleto AS " + DBGridParcela.Columns(6).DataField + ", " + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp.Duplicata AS " + DBGridParcela.Columns(7).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp.Local AS " + DBGridParcela.Columns(8).DataField + " ," + Chr(13)
    SQL = SQL + " CadLocCobranca.Nome AS " + DBGridParcela.Columns(9).DataField + "  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp,CadLocCobranca " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " VendaPedidoParcelaTmp.Local = CadLocCobranca.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY VendaPedidoParcelaTmp.Ordem "
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridVendaParcela.Close
    TblGridVendaParcela.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridParcela.DataSource = TblGridVendaParcela
    If Not (TblGridVendaParcela.EOF) Then TblGridVendaParcela.MoveLast
    On Error GoTo 0
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    Exit Sub
Incluir:
    SQL = "INSERT INTO VendaPedidoParcelaTmp (" + Chr(13)
    SQL = SQL + "Registro," + Chr(13)
    SQL = SQL + "Ordem," + Chr(13)
    SQL = SQL + "Vencimento," + Chr(13)
    SQL = SQL + "Valor," + Chr(13)
    SQL = SQL + "DescontoData," + Chr(13)
    SQL = SQL + "DescontoValor," + Chr(13)
    SQL = SQL + "Empresa, " + Chr(13)
    SQL = SQL + "Boleto, " + Chr(13)
    SQL = SQL + "Duplicata, " + Chr(13)
    SQL = SQL + "Local) " + Chr(13)
    SQL = SQL + "Values (" + Chr(13)
    SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)
    SQL = SQL + MSqlStr(PFormat(Ordem, "##")) + "," + Chr(13)
    SQL = SQL + MSqlDat(CDate(TxtDataBaseFatura) + Val(Prazo)) + "," + Chr(13)
    SQL = SQL + MSqlNum(ValorParcela) + "," + Chr(13)
    SQL = SQL + MSqlDat(CDate(TxtDataBaseFatura) + Val(Prazo)) + "," + Chr(13)
    SQL = SQL + MSqlNum(ValorDesconto) + "," + Chr(13)
    SQL = SQL + MSqlStr(EmpresaBasica) + ","
    SQL = SQL + MSqlStr("") + ","
    SQL = SQL + MSqlStr("") + ","
    SQL = SQL + MSqlStr(TxtLocal) + ")"
    AbreTabela.SqlSELECT (SQL)
    Return
End Sub
'*********************************************************************************************************************************
'************************************************** FISCAIS **********************************************************************
'*********************************************************************************************************************************
Private Sub TxtFiscaisCalcular_Change()
    If TxtFiscaisCalcular = "X" Then
        FraFiscaisDados.Enabled = False
    Else
        FraFiscaisDados.Enabled = True
    End If
    For A = 0 To 11
        TxtGridFiscais(A) = ""
    Next A
End Sub
Private Sub TxtFiscaisCalcular_DblClick()
    If Trim(TxtFiscaisCalcular) = "" Then TxtFiscaisCalcular = "X":  Exit Sub
    If TxtFiscaisCalcular = "X" Then TxtFiscaisCalcular = "":  Exit Sub
End Sub
Private Sub TxtFiscaisCalcular_GotFocus()
    TxtFiscaisCalcular.SelStart = 0
    TxtFiscaisCalcular.SelLength = Len(TxtFiscaisCalcular)
    TxtFiscaisCalcular.BackColor = &H80000016
End Sub
Private Sub TxtFiscaisCalcular_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtFiscaisCalcular_DblClick: KeyAscii = 0
End Sub
Private Sub TxtFiscaisCalcular_LostFocus()
    TxtFiscaisCalcular.BackColor = &H80000005
End Sub
Private Sub CmdFiscais_GotFocus(Index As Integer)
    ScrollFiscais.Value = 0
    FraFiscaisNavega.Left = 0
End Sub
Private Sub CmdFiscais_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdFiscais_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        TxtUsuarioFiscais.SetFocus
    End If
    If KeyAscii = 13 Then CmdFiscais(Index).SetFocus
End Sub
Private Sub CmdFiscais_Click(Index As Integer)
    If TxtGridFiscais(0) = "" Then
        On Error Resume Next
        TxtGridFiscais(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE VendaPedidoFiscaisTmp " + Chr(13)
    SQL = SQL + " WHERE TipoMovimento = " + MSqlStr(TxtGridFiscais(0)) + Chr(13)
    SQL = SQL + " AND   Cfop = " + MSqlStr(TxtGridFiscais(1)) + Chr(13)
    SQL = SQL + " AND   Aliquota = " + MSqlNum(TxtGridFiscais(2)) + Chr(13)
    SQL = SQL + " AND   Decreto = " + MSqlStr(TxtGridFiscais(3))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO VendaPedidoFiscaisTmp (" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "TipoMovimento," + Chr(13)
        SQL = SQL + "Cfop," + Chr(13)
        SQL = SQL + "Aliquota," + Chr(13)
        SQL = SQL + "Decreto," + Chr(13)
        SQL = SQL + "IcmsBase," + Chr(13)
        SQL = SQL + "IcmsST," + Chr(13)
        SQL = SQL + "IcmsIsento," + Chr(13)
        SQL = SQL + "IcmsOutras," + Chr(13)
        SQL = SQL + "IpiBase," + Chr(13)
        SQL = SQL + "IpiIsento," + Chr(13)
        SQL = SQL + "IpiOutras," + Chr(13)
        SQL = SQL + "IpiCredito )" + Chr(13)
        SQL = SQL + "Values (" + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)                            'Registro
        SQL = SQL + MSqlStr(TxtGridFiscais(0)) + "," + Chr(13)                      'TipoMovimento
        SQL = SQL + MSqlStr(TxtGridFiscais(1)) + "," + Chr(13)                      'Cfop
        SQL = SQL + MSqlNum(TxtGridFiscais(2)) + "," + Chr(13)                      'Aliquota
        SQL = SQL + MSqlStr(TxtGridFiscais(3)) + "," + Chr(13)                      'Decreto
        SQL = SQL + MSqlNum(TxtGridFiscais(4)) + "," + Chr(13)                      'IcmsBase
        SQL = SQL + MSqlNum(TxtGridFiscais(5)) + "," + Chr(13)                      'IcmsST
        SQL = SQL + MSqlNum(TxtGridFiscais(6)) + "," + Chr(13)                      'IcmsIsento
        SQL = SQL + MSqlNum(TxtGridFiscais(7)) + "," + Chr(13)                      'IcmsOutras
        SQL = SQL + MSqlNum(TxtGridFiscais(8)) + "," + Chr(13)                      'IpiBase
        SQL = SQL + MSqlNum(TxtGridFiscais(10)) + "," + Chr(13)                     'IpiIsento
        SQL = SQL + MSqlNum(TxtGridFiscais(10)) + "," + Chr(13)                     'IpiOutras
        SQL = SQL + MSqlNum(TxtGridFiscais(11)) + ")"                               'IpiCredito
        AbreTabela.SqlSELECT (SQL)
    End If
    DisplayFiscais
   '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " SUM(VendaPedidoFiscaisTmp.IcmsBase + VendaPedidoFiscaisTmp.IcmsIsento + VendaPedidoFiscaisTmp.IcmsOutras + VendaPedidoFiscaisTmp.IpiCredito) AS TotalContabil" + Chr(13)
    SQL = SQL + " FROM  VendaPedidoFiscaisTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TotalContabil = TblCons("TotalContabil")
    '****************************************************************************************************************************
    If TxtValorContabil <> "" Then
        If TotalContabil <> MVal(TxtValorContabil) And Opcao = "A" Then
            Ms = "Total Contabil Não Confere" + Chr(13) + Chr(13)
            Ms = Ms + "Fiscais  :    " + MFormat(TotalContabil, "9999999999#,##") + Chr(13)
            Ms = Ms + "Total     : " + TxtValorContabil
            MsgBox Ms, vbExclamation, "Atenção , Verifique ! ! !"
        End If
    End If
    '****************************************************************************************************************************
    On Error Resume Next
    TxtGridFiscais(0).SetFocus
End Sub
Private Sub DisplayFiscais()
    '****************************************************************************************************************************
    If GeradoDireto = True Then Exit Sub
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " VendaPedidoFiscaisTmp.TipoMovimento " + DBGridFiscais.Columns(0).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoFiscaisTmp.Cfop " + DBGridFiscais.Columns(1).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoFiscaisTmp.Aliquota " + DBGridFiscais.Columns(2).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoFiscaisTmp.Decreto " + DBGridFiscais.Columns(3).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoFiscaisTmp.IcmsBase " + DBGridFiscais.Columns(4).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoFiscaisTmp.IcmsSt AS " + DBGridFiscais.Columns(5).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoFiscaisTmp.IcmsIsento AS " + DBGridFiscais.Columns(6).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoFiscaisTmp.IcmsOutras AS " + DBGridFiscais.Columns(7).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoFiscaisTmp.IpiBase AS " + DBGridFiscais.Columns(8).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoFiscaisTmp.IpiIsento AS " + DBGridFiscais.Columns(9).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoFiscaisTmp.IpiOutras AS " + DBGridFiscais.Columns(10).DataField + " ," + Chr(13)
    SQL = SQL + " VendaPedidoFiscaisTmp.IpiCredito AS " + DBGridFiscais.Columns(11).DataField + ", " + Chr(13)
    SQL = SQL + " DECODE (ROWNUM,1,VendaPedidoFiscaisTmp.IcmsBase + VendaPedidoFiscaisTmp.IcmsIsento + VendaPedidoFiscaisTmp.IcmsOutras + VendaPedidoFiscaisTmp.IpiCredito + " + MSqlNum(TxtIcmsSt) + ",VendaPedidoFiscaisTmp.IcmsBase + VendaPedidoFiscaisTmp.IcmsIsento + VendaPedidoFiscaisTmp.IcmsOutras + VendaPedidoFiscaisTmp.IpiCredito) AS " + DBGridFiscais.Columns(12).DataField + ", " + Chr(13)
    SQL = SQL + " DECODE (ROWNUM,1," + Replace(TxtIcmsSt, ",", ".") + ",0) AS " + DBGridFiscais.Columns(13).DataField + "," + Chr(13)
    SQL = SQL + " ROUND(VendaPedidoFiscaisTmp.IcmsBase * VendaPedidoFiscaisTmp.Aliquota / 100 , 2) AS " + DBGridFiscais.Columns(14).DataField + " " + Chr(13)
    SQL = SQL + " FROM  VendaPedidoFiscaisTmp  " + Chr(13)
    SQL = SQL + " ORDER BY VendaPedidoFiscaisTmp.Aliquota,Decreto "
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridVendaPedidoFiscais.Close
    TblGridVendaPedidoFiscais.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridFiscais.DataSource = TblGridVendaPedidoFiscais
    TblGridVendaPedidoFiscais.MoveLast
    On Error GoTo 0
    '****************************************************************************************************************************
    For A = 0 To 11
        TxtGridFiscais(A) = ""
    Next A
End Sub
Private Sub CmdFiscaisFirst_Click()
    If Not (TblGridVendaPedidoFiscais.EOF) Then TblGridVendaPedidoFiscais.MoveFirst
    CmdFiscaisFirst.SetFocus
End Sub
Private Sub CmdFiscaisPrevious_Click()
    On Error Resume Next
    If Not TblGridVendaPedidoFiscais.BOF Then TblGridVendaPedidoFiscais.MovePrevious
    If DBGridFiscais.Row < 0 Then TblGridVendaPedidoFiscais.MoveFirst
    CmdFiscaisPrevious.SetFocus
End Sub
Private Sub CmdFiscaisNext_Click()
    If Not TblGridVendaPedidoFiscais.EOF Then TblGridVendaPedidoFiscais.MoveNext
    If DBGridFiscais.Row < 0 Then TblGridVendaPedidoFiscais.MoveLast
    CmdFiscaisNext.SetFocus
End Sub
Private Sub CmdFiscaisLast_Click()
    If Not (TblGridVendaPedidoFiscais.EOF) Then TblGridVendaPedidoFiscais.MoveLast
    CmdFiscaisLast.SetFocus
End Sub
Private Sub DBGridFiscais_DblClick()
    If DBGridFiscais.Col = 0 Then
        SQL = "SELECT Nome FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(DBGridFiscais.Columns(0))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MsgBox TblCons("Nome"), vbExclamation, "Atenção  ! ! !"
        Set TblCons = Nothing
    End If
    If DBGridFiscais.Col = 1 Then
        SQL = "SELECT Nome FROM LivCfop WHERE Codigo = " + MSqlStr(DBGridFiscais.Columns(1))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MsgBox TblCons("Nome"), vbExclamation, "Atenção  ! ! !"
        Set TblCons = Nothing
    End If
End Sub
Private Sub DBGridFiscais_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 11
        TxtGridFiscais(A) = DBGridFiscais.Columns(A)
    Next A
    TxtGridFiscais(0).SetFocus
End Sub
Private Sub TxtGridFiscais_GotFocus(Index As Integer)

    If TxtEntSai = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Tipo de Entrada ou Saida", vbExclamation, "Atenção ! ! !": TxtEntSai.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtEmpresa = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Empresa", vbExclamation, "Atenção ! ! !": TxtEmpresa.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtDestinatario = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Destinatario", vbExclamation, "Atenção ! ! !": TxtDestinatario.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtTipoMovimento = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Tipo de Movimento", vbExclamation, "Atenção ! ! !": TxtTipoMovimento.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtCfop = "" Then TabNavegacao.Tab = 0: MsgBox "Informe CFOP", vbExclamation, "Atenção ! ! !": TxtCfop.SetFocus: Screen.MousePointer = 0: Exit Sub
    If Index = 0 Or Index = 1 Or Index = 3 Then MensStatusBar "[F1]-Grid"
    TxtGridFiscais(Index).SelStart = 0
    TxtGridFiscais(Index).SelLength = Len(TxtGridFiscais(Index))
    TxtGridFiscais(Index).BackColor = &H80000016
    Scroll = 0
    For A = 0 To Index
        Scroll = Scroll + TxtGridFiscais(A).Width
    Next A
    Scroll = Scroll - 8000
    If Scroll < 120 Then Scroll = 120
    ScrollFiscais.Value = Scroll
    FraFiscaisNavega.Left = -ScrollFiscais.Value
End Sub
Private Sub TxtGridFiscais_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
    If Index = 0 Or Index = 1 Or Index = 3 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridFiscais(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridFiscais(Index)
            If Index = 0 Then FrmGridCadTipoMovimento.Show
            If Index = 1 Then FrmGridLivCFOP.Show
            If Index = 2 Then FrmGridLivDepartamento.Show
        End If
    End If
End Sub
Private Sub TxtGridFiscais_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 11 Then
            CmdFiscais(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 0 Then
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridFiscais_LostFocus(Index As Integer)
    TxtGridFiscais(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridFiscais(0) = "" And FocoPoint = False Then
        On Error Resume Next
        CmdOkEfetivar.SetFocus
        Exit Sub
    End If
    If Len(TxtGridFiscais(Index)) <> 0 Then
        MascTip = ""
        For A = 1 To 11
            If A = 0 Then MascTip = "###"                  'TipoMovimento
            If A = 1 Then MascTip = "####"                 'Cfop
            If A = 2 Then MascTip = "9#,##"                'Aliquota
            If A = 3 Then MascTip = "####"                 'Decreto
            If A = 4 Then MascTip = "99999999#,##"         'IcmsBase
            If A = 5 Then MascTip = "99999999#,##"         'OutrosDescontos
            If A = 6 Then MascTip = "99999999#,##"         'IcmsIsento
            If A = 7 Then MascTip = "99999999#,##"         'IcmsOutras
            If A = 8 Then MascTip = "99999999#,##"         'IpiBase
            If A = 9 Then MascTip = "99999999#,##"         'IpiIsento
            If A = 10 Then MascTip = "99999999#,##"        'IpiOutras
            If A = 12 Then MascTip = "99999999#,##"        'IpiCredito
            If MascTip <> "" Then
                MascCpo = TxtGridFiscais(A): Mascara: TxtGridFiscais(A) = MascRet
            End If
        Next A
        If Index = 3 Then
            MascCpo = TxtGridFiscais(Index): Mascara
            SQL = "SELECT * FROM VendaPedidoFiscaisTmp "
            SQL = SQL + " WHERE TipoMovimento = " + MSqlStr(TxtGridFiscais(0))
            SQL = SQL + " AND   Cfop = " + MSqlStr(TxtGridFiscais(1))
            SQL = SQL + " AND   Aliquota = " + MSqlNum(TxtGridFiscais(2))
            SQL = SQL + " AND   Decreto = " + MSqlStr(TxtGridFiscais(3))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 1 To 11
                    If (IsNull(TblCons(A + 1))) Then
                        TxtGridFiscais(A) = ""
                    End If
                Next A
            End If
        End If
        If Index >= 4 And Index <= 11 Then
            MascTip = "99999999#,##": MascCpo = TxtGridFiscais(Index): Mascara: TxtGridFiscais(Index) = MascRet
        End If
    End If
End Sub
'*********************************************************************************************************************************
'************************************************** COMISSAO *********************************************************************
'*********************************************************************************************************************************
Private Sub TxtComissaoCalcular_DblClick()
    If Trim(TxtComissaoCalcular) = "" Then TxtComissaoCalcular = "X": DisplayComissao: Exit Sub
    If TxtComissaoCalcular = "X" Then TxtComissaoCalcular = "": DisplayComissao: Exit Sub
    If TxtComissaoCalcular = "R" Then
        Msg = MsgBox("Deseja desmarcar a comissão deste Pedido  para carregar novamente ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
        If Msg = vbYes Then
           TxtComissaoCalcular = "": DisplayComissao: Exit Sub
        End If
    End If
End Sub
Private Sub CmdComissao_GotFocus(Index As Integer)
    ScrollComissao.Value = 0
    FraComissaoNavega.Left = 0
End Sub
Private Sub CmdComissao_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdComissao_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdComissao(Index).SetFocus
End Sub
Private Sub CmdComissao_Click(Index As Integer)
    If TxtComissaoCalcular = "X" Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " Comissao " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " VendaPedidoComissaoTmp" + " " + Chr(13)
        SQL = SQL + " CadProduto"
        SQL = SQL + " WHERE Produto = " + MSqlStr(TxtGridComissao(0))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If MVal(TblCons("Comissao")) <> MVal(TxtGridComissao(2)) Then
            TxtComissaoCalcular = ""
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    If TxtGridComissao(0) = "" Then
        TxtGridComissao(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE VendaPedidoComissaoTmp " + Chr(13)
    SQL = SQL + "WHERE Produto = " + MSqlStr(TxtGridComissao(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO VendaPedidoComissaoTmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Produto" + ", " + Chr(13)
        SQL = SQL + "Comissao" + ", " + Chr(13)
        SQL = SQL + "TotalVenda" + ", " + Chr(13)
        SQL = SQL + "Total" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridComissao(0)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(MStr(TxtGridComissao(2))) + ", " + Chr(13)
        SQL = SQL + MSqlStr(MStr(TxtGridComissao(3))) + ", " + Chr(13)
        SQL = SQL + MSqlStr(MStr(TxtGridComissao(4))) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayComissao
    '****************************************************************************************************************************
    For A = 0 To 4
        TxtGridComissao(A) = ""
    Next A
    TxtGridComissao(0).SetFocus
End Sub
Private Sub CmdInstrucaoComissao_Click()
        HelpHtm = "F:\Integrado\Help\VendaPedidoComissao.Htm"
        FrmHelpHtm.Show
        Exit Sub
End Sub
Private Sub DisplayComissao()
    CalcularComissao
    '****************************************************************************************************************************
    If GeradoDireto = True Then Exit Sub
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " VendaPedidoComissaoTmp.Produto AS " + DBGridComissao.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadProduto.Nome AS " + DBGridComissao.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " VendaPedidoComissaoTmp.Comissao AS " + DBGridComissao.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " VendaPedidoComissaoTmp.TotalVenda AS " + DBGridComissao.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " VendaPedidoComissaoTmp.Total AS " + DBGridComissao.Columns(4).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " VendaPedidoComissaoTmp" + " ," + Chr(13)
    SQL = SQL + " CadProduto"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " VendaPedidoComissaoTmp.Produto = CadProduto.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY VendaPedidoComissaoTmp.Produto"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridVendaPedidoComissao.Close
    TblGridVendaPedidoComissao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridComissao.DataSource = TblGridVendaPedidoComissao
    TblGridVendaPedidoComissao.MoveLast
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = "SELECT Sum(TotalVenda) AS TotalVenda , Sum(Total) AS Total FROM VendaPedidoComissaoTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCons(0))) Then
        MascTip = "9999999#.##": MascCpo = TblCons(0): Mascara: LblTotalVenda = MascRet
    End If
    If Not (IsNull(TblCons(1))) Then
        MascTip = "9999999#.##": MascCpo = TblCons(1): Mascara: LblTotalComissao = MascRet
    End If
    Set TblCons = Nothing
   '****************************************************************************************************************************
End Sub
Private Sub CalcularComissao()
    If IntegracaoTerceiros = True Then Exit Sub
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then Exit Sub
    '****************************************************************************************************************************
    If TxtComissaoCalcular = "" Or TxtComissaoCalcular = "R" Then GoTo 1000
    If TxtComissao = "" Then TxtComissao = "0"
    SQL = "SELECT Comissao FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblCons("Comissao")) Then
        SQL = "DELETE VendaPedidoComissaoTmp "
        AbreTabela.SqlSELECT (SQL)
        Set TblCons = Nothing
        Exit Sub
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "DELETE VendaPedidoComissaoTmp "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO  VendaPedidoComissaoTmp (Registro,Produto)" + Chr(13)
    SQL = SQL + " (SELECT Registro,Produto FROM VendaPedidoItemTmp )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT Produto, Total - Desconto AS Total ,Unitario, Quantidade,Custo  FROM VendaPedidoItemTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = " SELECT Comissao  FROM VendaComissaoTabCliPro" + Chr(13)
            SQL = SQL + " WHERE Cliente = " + MSqlStr(TxtDestinatario)
            SQL = SQL + " AND   Produto = " + MSqlStr(TblCons("Produto"))
            Set TblConsComissao = AbreTabela.SqlSELECT(SQL)
            If TblConsComissao.EOF Then
                Set TblConsComissao = Nothing
                SQL = " SELECT Comissao  FROM VendaComissaoTabAssPro" + Chr(13)
                SQL = SQL + " WHERE Associado = " + MSqlStr(TxtAssociado)
                SQL = SQL + " AND   Produto = " + MSqlStr(TblCons("Produto"))
                Set TblConsComissao = AbreTabela.SqlSELECT(SQL)
                If TblConsComissao.EOF Then
                    PerComissao = MStr(TxtComissao)
                Else
                    PerComissao = MStr(TblConsComissao("Comissao"))
                End If
            Else
                PerComissao = MStr(TblConsComissao("Comissao"))
            End If
            Set TblConsComissao = Nothing
            '********************************************************************************************************************
            SQL = "UPDATE  VendaPedidoComissaoTmp SET " + Chr(13)
            SQL = SQL + " Comissao = " + MSqlNum(PerComissao) + Chr(13)
            SQL = SQL + " WHERE Produto = " + MSqlStr(TblCons("Produto")) + Chr(13)
            SQL = SQL + " AND (" + Chr(13)
            If MVal(PerComissao) <> 0 Then
                SQL = SQL + " Comissao = " + MSqlStr("0") + Chr(13)
                SQL = SQL + " OR " + Chr(13)
            End If
            SQL = SQL + " Comissao IS NULL)"
            AbreTabela.SqlSELECT (SQL)
            TotalVenda = MStr(TblCons("Quantidade") * (TblCons("Unitario")))
            SQL = "UPDATE  VendaPedidoComissaoTmp SET " + Chr(13)
            SQL = SQL + " TotalVenda = " + AspTip + TotalVenda + AspTip + " ," + Chr(13)
            SQL = SQL + " Total = " + AspTip + TotalVenda + AspTip + "  " + " * Comissao / 100" + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Produto = " + MSqlStr(TblCons("Produto"))
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    If MVal(TxtComissao) <> 0 Then
        SQL = "UPDATE  VendaPedidoComissaoTmp SET " + Chr(13)
        SQL = SQL + " Comissao = " + MSqlNum(TxtComissao) + " ," + Chr(13)
        SQL = SQL + " Total = TotalVenda /100 *" + MSqlNum(TxtComissao) + "  " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
1000
    '****************************************************************************************************************************
    SQL = "SELECT Sum(TotalVenda) AS TotalVenda , Sum(Total) AS Total FROM VendaPedidoComissaoTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCons(0))) Then
        MascTip = "9999999#.##": MascCpo = TblCons(0): Mascara: LblTotalVenda = MascRet
    End If
    If Not (IsNull(TblCons(1))) Then
        MascTip = "9999999#.##": MascCpo = TblCons(1): Mascara: LblTotalComissao = MascRet
    End If
    Set TblCons = Nothing
End Sub
Private Sub CmdComissaoFirst_Click()
    If Not (TblGridVendaPedidoComissao.EOF) Then TblGridVendaPedidoComissao.MoveFirst
    CmdComissaoFirst.SetFocus
End Sub
Private Sub CmdComissaoPrevious_Click()
    On Error Resume Next
    If Not TblGridVendaPedidoComissao.BOF Then TblGridVendaPedidoComissao.MovePrevious
    If DBGridComissao.Row < 0 Then TblGridVendaPedidoComissao.MoveFirst
    CmdComissaoPrevious.SetFocus
End Sub
Private Sub CmdComissaoNext_Click()
    If Not TblGridVendaPedidoComissao.EOF Then TblGridVendaPedidoComissao.MoveNext
    If DBGridComissao.Row < 0 Then TblGridVendaPedidoComissao.MoveLast
    CmdComissaoNext.SetFocus
End Sub
Private Sub CmdComissaoLast_Click()
    If Not (TblGridVendaPedidoComissao.EOF) Then TblGridVendaPedidoComissao.MoveLast
    CmdComissaoLast.SetFocus
End Sub
Private Sub DBGridComissao_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 4
        TxtGridComissao(A) = DBGridComissao.Columns(A)
    Next A
    TxtGridComissao(0).SetFocus
End Sub
Private Sub TxtGridComissao_GotFocus(Index As Integer)


    If TxtEntSai = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Tipo de Entrada ou Saida", vbExclamation, "Atenção ! ! !": TxtEntSai.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtEmpresa = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Empresa", vbExclamation, "Atenção ! ! !": TxtEmpresa.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtDestinatario = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Destinatario", vbExclamation, "Atenção ! ! !": TxtDestinatario.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtTipoMovimento = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Tipo de Movimento", vbExclamation, "Atenção ! ! !": TxtTipoMovimento.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtCfop = "" Then TabNavegacao.Tab = 0: MsgBox "Informe CFOP", vbExclamation, "Atenção ! ! !": TxtCfop.SetFocus: Screen.MousePointer = 0: Exit Sub




    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    '****************************************************************************************************************************
    TxtGridComissao(Index).SelStart = 0
    TxtGridComissao(Index).SelLength = Len(TxtGridComissao(Index))
    TxtGridComissao(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridComissao(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000 * (Me.Width / 11595)
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollComissao.Value = ScrollPosicao
    FraComissaoNavega.Left = -ScrollComissao.Value
End Sub
Private Sub TxtGridComissao_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridComissao(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridComissao(Index)
            FrmGridCadProduto.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridComissao_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 2 Then
            CmdComissao(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 0 Then
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridComissao_LostFocus(Index As Integer)
    Dim Masc(4) As String
    Masc(0) = "#####-#"                 'Produto
    Masc(1) = ""                        'Nome
    Masc(2) = "999#.###"                'Comissao
    Masc(3) = "9999999999#,##"          'TotalVenda
    Masc(4) = "9999999999#,##"          'TotalComissao
    TxtGridComissao(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridComissao(0) = "" And FocoPoint = False Then
        For A = 0 To 4
            TxtGridComissao(A) = ""
        Next A
        CmdOkEfetivar.SetFocus
        Exit Sub
    End If
    If Len(TxtGridComissao(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridComissao(Index): Mascara: TxtGridComissao(Index) = MascRet
        End If
        If Index = 0 Then
            MascCpo = TxtGridComissao(Index): Mascara: TxtGridComissao(Index) = MascRet
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " VendaPedidoComissaoTmp.Produto AS " + DBGridComissao.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadProduto.Nome AS " + DBGridComissao.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " VendaPedidoComissaoTmp.Comissao AS " + DBGridComissao.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " VendaPedidoComissaoTmp.TotalVenda AS " + DBGridComissao.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " VendaPedidoComissaoTmp.Total AS " + DBGridComissao.Columns(4).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " VendaPedidoComissaoTmp" + " ," + Chr(13)
            SQL = SQL + " CadProduto"
            SQL = SQL + " WHERE VendaPedidoComissaoTmp.Produto = CadProduto.Codigo " + Chr(13)
            SQL = SQL + " AND   VendaPedidoComissaoTmp.Produto = " + MSqlStr(TxtGridComissao(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 4
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridComissao(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridComissao(A): Mascara: TxtGridComissao(A) = MascRet
                        End If
                    Else
                        TxtGridComissao(A) = ""
                    End If
                Next A
            Else
                Set TblCons = Nothing
                SQL = "SELECT * FROM CadProduto " + Chr(13)
                SQL = SQL + "WHERE Codigo = " + MSqlStr(TxtGridComissao(Index))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    MsgBox "Não Cadastrado", vbExclamation, "Atenção ! ! !"
                    TxtGridComissao(Index).SetFocus
                    Set TblCons = Nothing
                    Exit Sub
                Else
                    TxtGridComissao(Index + 1) = TblCons("Nome")
                End If
            End If
            Set TblCons = Nothing
        End If
        '***********************************************************
        '******************* FAÇATRATAMENTO ************************
        '***********************************************************
        If Index = 0 Then
            SQL = "SELECT Total,Desconto FROM VendaPedidoItemTmp " + Chr(13)
            SQL = SQL + "WHERE Produto = " + MSqlStr(TxtGridComissao(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                MsgBox "Produto Não Cadastrado neste Pedido ", vbExclamation, "Atenção ! ! !"
                TxtGridComissao(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            Else
                MascTip = Masc(3): MascCpo = TblCons("Total") - TblCons("Desconto"): Mascara
                TxtGridComissao(3) = MascRet                   'TotalVenda
            End If
        End If
        Set TblCons = Nothing
        Comissao = MVal(TxtGridComissao(2)) * MVal(TxtGridComissao(3)) / 100
        MascTip = Masc(4): MascCpo = Comissao: Mascara
        TxtGridComissao(4) = MascRet                          'TotalComissao
    End If
End Sub
'***********************************************************
'******************* SERVICO *******************************
'***********************************************************
Private Sub CmdServico_GotFocus(Index As Integer)
    ScrollServico.Value = 0
    FraServicoNavega.Left = 0
End Sub
Private Sub CmdServico_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdServico_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdServico(Index).SetFocus
End Sub
Private Sub CmdServico_Click(Index As Integer)
    If TxtRegistro = "" Then Exit Sub
    If ColunaVrServicosel = "" Then ColunaVrServicosel = "Produto"
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " VendaPedidoServTmp.Produto AS " + DBGridServico.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CadProduto.NomeReduzido AS " + DBGridServico.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " VendaPedidoServTmp.Horas AS " + DBGridServico.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " VendaPedidoServTmp.Quantidade AS " + DBGridServico.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " VendaPedidoServTmp.Unitario AS " + DBGridServico.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " VendaPedidoServTmp.Desconto AS " + DBGridServico.Columns(5).DataField + " , " + Chr(13)
        SQL = SQL + " VendaPedidoServTmp.Total AS " + DBGridServico.Columns(6).DataField + " , " + Chr(13)
        SQL = SQL + " VendaPedidoServTmp.Iss AS " + DBGridServico.Columns(7).DataField + " , " + Chr(13)
        SQL = SQL + " VendaPedidoServTmp.Descricao1 AS " + DBGridServico.Columns(8).DataField + " , " + Chr(13)
        SQL = SQL + " VendaPedidoServTmp.Descricao2 AS " + DBGridServico.Columns(9).DataField + " , " + Chr(13)
        SQL = SQL + " VendaPedidoServTmp.Descricao3 AS " + DBGridServico.Columns(10).DataField + " , " + Chr(13)
        SQL = SQL + " VendaPedidoServTmp.Descricao4 AS " + DBGridServico.Columns(11).DataField + " , " + Chr(13)
        SQL = SQL + " VendaPedidoServTmp.Custo AS " + DBGridServico.Columns(12).DataField + "  " + Chr(13)
        SQL = SQL + " FROM  VendaPedidoServTmp" + " ," + Chr(13)
        SQL = SQL + " CadProduto"
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " VendaPedidoServTmp.Produto = CadProduto.Codigo " + Chr(13)
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaVrServicosel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaVrServicosel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",VendaPedidoServTmp.Produto"
        Else
            SQL = SQL + " ORDER BY VendaPedidoServTmp.Produto"
        End If
        '---------------------------------------------------------
        On Error Resume Next
        TblGridVendaPedidoServ.Close
        On Error GoTo 0
        TblGridVendaPedidoServ.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridServico.DataSource = TblGridVendaPedidoServ
        If Not (TblGridVendaPedidoServ.EOF) Then TblGridVendaPedidoServ.MoveFirst
        '---------------------------------------------------------
        CmdServicoDisp
        '---------------------------------------------------------
        Exit Sub
    End If
    If TxtGridServico(0) = "" Then
        TxtGridServico(0).SetFocus
        Exit Sub
    End If
    '-----------------------------------------
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para AS Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    '-----------------------------------------
    If TxtGridServico(0) = "" Then TxtGridServico(0).SetFocus: Exit Sub
    If TxtGridServico(1) = "" Then TxtGridServico(1).SetFocus: Exit Sub
    If TxtGridServico(2) = "" Then TxtGridServico(2).SetFocus: Exit Sub
    If TxtGridServico(3) = "" Then TxtGridServico(3).SetFocus: Exit Sub
    If TxtGridServico(4) = "" Then TxtGridServico(4).SetFocus: Exit Sub
    If TxtGridServico(5) = "" Then TxtGridServico(5) = "0,00"
    If TxtGridServico(6) = "" Then TxtGridServico(6).SetFocus: Exit Sub
    If TxtGridServico(7) = "" Then TxtGridServico(7).SetFocus: Exit Sub
   'If TxtGridServico(8) = "" Then TxtGridServico(8).SetFocus: Exit Sub
   'If TxtGridServico(9) = "" Then TxtGridServico(9).SetFocus: Exit Sub
   'If TxtGridServico(10) = "" Then TxtGridServico(10).SetFocus: Exit Sub
    '---------------- GRAVAR -----------------
    SQL = "DELETE VendaPedidoServTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Produto = " + MSqlStr(TxtGridServico(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO VendaPedidoServTmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Produto" + ", " + Chr(13)
        SQL = SQL + "Horas" + ", " + Chr(13)
        SQL = SQL + "Quantidade" + ", " + Chr(13)
        SQL = SQL + "Unitario" + ", " + Chr(13)
        SQL = SQL + "Desconto" + ", " + Chr(13)
        SQL = SQL + "Total" + ", " + Chr(13)
        SQL = SQL + "Iss" + ", " + Chr(13)
        SQL = SQL + "Descricao1" + ", " + Chr(13)
        SQL = SQL + "Descricao2" + ", " + Chr(13)
        SQL = SQL + "Descricao3" + ", " + Chr(13)
        SQL = SQL + "Descricao4" + ", " + Chr(13)
        SQL = SQL + "Custo" + ")" + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridServico(0)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridServico(2)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridServico(3)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridServico(4)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridServico(5)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridServico(6)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridServico(7)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridServico(8)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridServico(9)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridServico(10)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridServico(11)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridServico(12)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '---------------------------------------------------------
    DisplayServico
    '---------------------------------------------------------
    For A = 0 To 12
        TxtGridServico(A) = ""
    Next A
    Calcular
    TxtGridServico(0).SetFocus
End Sub
Private Sub DisplayServico()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " VendaPedidoServTmp.Produto AS " + DBGridServico.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadProduto.NomeReduzido AS " + DBGridServico.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " VendaPedidoServTmp.Horas AS " + DBGridServico.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " VendaPedidoServTmp.Quantidade AS " + DBGridServico.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " VendaPedidoServTmp.Unitario AS " + DBGridServico.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " VendaPedidoServTmp.Desconto AS " + DBGridServico.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " VendaPedidoServTmp.Total AS " + DBGridServico.Columns(6).DataField + " , " + Chr(13)
    SQL = SQL + " VendaPedidoServTmp.Iss AS " + DBGridServico.Columns(7).DataField + " , " + Chr(13)
    SQL = SQL + " VendaPedidoServTmp.Descricao1 AS " + DBGridServico.Columns(8).DataField + " , " + Chr(13)
    SQL = SQL + " VendaPedidoServTmp.Descricao2 AS " + DBGridServico.Columns(9).DataField + " , " + Chr(13)
    SQL = SQL + " VendaPedidoServTmp.Descricao3 AS " + DBGridServico.Columns(10).DataField + " , " + Chr(13)
    SQL = SQL + " VendaPedidoServTmp.Descricao4 AS " + DBGridServico.Columns(11).DataField + " , " + Chr(13)
    SQL = SQL + " VendaPedidoServTmp.Custo AS " + DBGridServico.Columns(12).DataField + "  " + Chr(13)
    SQL = SQL + " FROM VendaPedidoServTmp" + " ," + Chr(13)
    SQL = SQL + " CadProduto"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " VendaPedidoServTmp.Produto = CadProduto.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY VendaPedidoServTmp.Produto"
    '---------------------------------------------------------
    On Error Resume Next
    TblGridVendaPedidoServ.Close
    On Error GoTo 0
    TblGridVendaPedidoServ.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridServico.DataSource = TblGridVendaPedidoServ
    If Not (TblGridVendaPedidoServ.EOF) Then TblGridVendaPedidoServ.MoveLast
'***********************************************************
    CmdServicoScroll.Min = 1
    If TblGridVendaPedidoServ.RecordCount > 2 Then
       CmdServicoScroll.Max = TblGridVendaPedidoServ.RecordCount
    Else
       CmdServicoScroll.Max = 2
    End If
    CmdServicoScroll.Value = CmdServicoScroll.Max
'***********************************************************
End Sub
Private Sub CmdServicoFirst_Click()
    On Error Resume Next
    If Not (TblGridVendaPedidoServ.EOF) Then TblGridVendaPedidoServ.MoveFirst
    CmdServicoFirst.SetFocus
'***********************************************************
    CmdServicoScroll.Min = 1
    CmdServicoScroll.Value = 1
    CmdServicoDisp
'***********************************************************
End Sub
Private Sub CmdServicoPrevious_Click()
    On Error Resume Next
    If Not TblGridVendaPedidoServ.BOF Then TblGridVendaPedidoServ.MovePrevious
    If DBGridServico.Row < 0 Then TblGridVendaPedidoServ.MoveFirst
    CmdServicoPrevious.SetFocus
'***********************************************************
    If CmdServicoScroll.Value > CmdServicoScroll.Min Then CmdServicoScroll.Value = CmdServicoScroll.Value - 1
    CmdServicoDisp
'***********************************************************
End Sub
Private Sub CmdServicoNext_Click()
    On Error Resume Next
    If Not TblGridVendaPedidoServ.EOF Then TblGridVendaPedidoServ.MoveNext
    If DBGridServico.Row < 0 Then TblGridVendaPedidoServ.MoveLast
    CmdServicoNext.SetFocus
'***********************************************************
    If CmdServicoScroll.Value > CmdServicoScroll.Min Then CmdServicoScroll.Value = CmdServicoScroll.Value + 1
    CmdServicoDisp
'***********************************************************
End Sub
Private Sub CmdServicoLast_Click()
    On Error Resume Next
    If Not (TblGridVendaPedidoServ.EOF) Then TblGridVendaPedidoServ.MoveLast
    CmdServicoLast.SetFocus
'***********************************************************
    CmdServicoScroll.Min = 1
    CmdServicoScroll.Value = CmdServicoScroll.Max
'***********************************************************
End Sub
Private Sub CmdServicoscroll_Scroll()
    On Error Resume Next
    If Not (TblGridVendaPedidoServ.EOF) Then TblGridVendaPedidoServ.MoveFirst
    For A = 1 To CmdServicoScroll.Value - 1
        If Not TblGridVendaPedidoServ.EOF Then TblGridVendaPedidoServ.MoveNext
    Next A
    If DBGridServico.Row < 0 Then TblGridVendaPedidoServ.MoveLast
    CmdServicoDisp
End Sub
Private Sub CmdServicoDisp()
   On Error Resume Next
    ColunaVrServicosel = DBGridServico.Columns(DBGridServico.SelStartCol).DataField
    CmdServico(2).ToolTipText = "Classificar por " + ColunaVrServicosel
    On Error Resume Next
    For A = 0 To 12
        TxtGridServico(A) = DBGridServico.Columns(A)
    Next A
End Sub
Private Sub DBGridServico_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaVrServicosel = DBGridServico.Columns(DBGridServico.SelStartCol).DataField
    CmdServico(2).ToolTipText = "Classificar por " + ColunaVrServicosel
    On Error Resume Next
    For A = 0 To 12
        TxtGridServico(A) = DBGridServico.Columns(A)
    Next A
    TxtGridServico(0).SetFocus
End Sub
Private Sub TxtGridServico_GotFocus(Index As Integer)
    If TxtEntSai = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Tipo de Entrada ou Saida", vbExclamation, "Atenção ! ! !": TxtEntSai.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtEmpresa = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Empresa", vbExclamation, "Atenção ! ! !": TxtEmpresa.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtDestinatario = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Destinatario", vbExclamation, "Atenção ! ! !": TxtDestinatario.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtTipoMovimento = "" Then TabNavegacao.Tab = 0: MsgBox "Informe Tipo de Movimento", vbExclamation, "Atenção ! ! !": TxtTipoMovimento.SetFocus: Screen.MousePointer = 0: Exit Sub
    If TxtCfop = "" Then TabNavegacao.Tab = 0: MsgBox "Informe CFOP", vbExclamation, "Atenção ! ! !": TxtCfop.SetFocus: Screen.MousePointer = 0: Exit Sub
    '----------------------------------------------------------------------------------
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    '---------------------------------------------------------
    TxtGridServico(Index).SelStart = 0
    TxtGridServico(Index).SelLength = Len(TxtGridServico(Index))
    TxtGridServico(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridServico(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollServico.Value = ScrollPosicao
    FraServicoNavega.Left = -ScrollServico.Value
End Sub
Private Sub TxtGridServico_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridServico(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridServico(Index)
            Transfer = "Servico"
            FrmGridCadProduto.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridServico_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridServico(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 0 Then TxtGridServico(2).SetFocus: Exit Sub
        If Index = 6 Then TxtGridServico(8).SetFocus: Exit Sub
        If Index > 8 And TxtGridServico(Index) = "" Then CmdServico(0).SetFocus: Exit Sub
        If Index = 12 Then
            CmdServico(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridServico_LostFocus(Index As Integer)
     Dim Masc(12) As String
     Masc(0) = "#####-#"                 'Produto
     Masc(1) = ""                        'NomeReduzido
     Masc(2) = "##:##"                   'Horas
     Masc(3) = "99999#"                  'Quantidade
     Masc(4) = "999999#,##"              'Unitario
     Masc(5) = "999999#.##"              'Desconto
     Masc(6) = "999999999999#,##"        'Total
     Masc(7) = "99#,##"                  'Iss
     Masc(8) = ""                        'Descricao1
     Masc(9) = ""                        'Descricao2
     Masc(10) = ""                       'Descricao3
     Masc(11) = ""                       'Descricao4
     Masc(12) = "999999#,##"             'Custo
     TxtGridServico(Index).BackColor = &H80000018
     MensStatusBar ""
     If TxtGridServico(0) = "" And FocoPoint = False Then
         For A = 0 To 12
             TxtGridServico(A) = ""
         Next A
         Exit Sub
     End If
     If Len(TxtGridServico(Index)) <> 0 Then
         MascMsg = "": MascTip = Masc(Index)
         If MascTip <> "" Then
             MascCpo = TxtGridServico(Index): Mascara: TxtGridServico(Index) = MascRet
         End If
         If Index = 0 Then
             SQL = "SELECT " + Chr(13)
             SQL = SQL + " VendaPedidoServTmp.Produto AS " + DBGridServico.Columns(0).DataField + " , " + Chr(13)
             SQL = SQL + " CadProduto.NomeReduzido AS " + DBGridServico.Columns(1).DataField + " , " + Chr(13)
             SQL = SQL + " VendaPedidoServTmp.Horas AS " + DBGridServico.Columns(2).DataField + " , " + Chr(13)
             SQL = SQL + " VendaPedidoServTmp.Quantidade AS " + DBGridServico.Columns(3).DataField + " , " + Chr(13)
             SQL = SQL + " VendaPedidoServTmp.Unitario AS " + DBGridServico.Columns(4).DataField + " , " + Chr(13)
             SQL = SQL + " VendaPedidoServTmp.Desconto AS " + DBGridServico.Columns(5).DataField + " , " + Chr(13)
             SQL = SQL + " VendaPedidoServTmp.Total AS " + DBGridServico.Columns(6).DataField + " , " + Chr(13)
             SQL = SQL + " VendaPedidoServTmp.Iss AS " + DBGridServico.Columns(7).DataField + " , " + Chr(13)
             SQL = SQL + " VendaPedidoServTmp.Descricao1 AS " + DBGridServico.Columns(8).DataField + " , " + Chr(13)
             SQL = SQL + " VendaPedidoServTmp.Descricao2 AS " + DBGridServico.Columns(9).DataField + " , " + Chr(13)
             SQL = SQL + " VendaPedidoServTmp.Descricao3 AS " + DBGridServico.Columns(10).DataField + " , " + Chr(13)
             SQL = SQL + " VendaPedidoServTmp.Descricao4 AS " + DBGridServico.Columns(11).DataField + " , " + Chr(13)
             SQL = SQL + " VendaPedidoServTmp.Custo AS " + DBGridServico.Columns(12).DataField + "   " + Chr(13)
             SQL = SQL + " FROM VendaPedidoServTmp" + " ," + Chr(13)
             SQL = SQL + " CadProduto"
             SQL = SQL + " WHERE " + Chr(13)
             SQL = SQL + " VendaPedidoServTmp.Produto = CadProduto.Codigo " + Chr(13)
             SQL = SQL + " AND  VendaPedidoServTmp.Produto = " + MSqlStr(TxtGridServico(Index))
             Set TblCons = AbreTabela.SqlSELECT(SQL)
             If Not (TblCons.EOF) Then
                 For A = 0 To 12
                     If Not (IsNull(TblCons(A))) Then
                         TxtGridServico(A) = TblCons(A)
                         MascMsg = "": MascTip = Masc(A)
                         If MascTip <> "" Then
                             MascCpo = TxtGridServico(A): Mascara: TxtGridServico(A) = MascRet
                         End If
                     Else
                         TxtGridServico(A) = ""
                     End If
                 Next A
             Else
                 Set TblCons = Nothing
                 SQL = "SELECT NomeReduzido AS Nome,Setor FROM CadProduto " + Chr(13)
                 SQL = SQL + "WHERE " + Chr(13)
                 SQL = SQL + "Codigo = " + MSqlStr(TxtGridServico(0))
                 Set TblCons = AbreTabela.SqlSELECT(SQL)
                 If TblCons.EOF Then
                     MsgBox "Serviço Não Cadastrado como Produto", vbExclamation, "Atenção !!!"
                     TxtGridServico(Index).SetFocus
                     Set TblCons = Nothing
                     Exit Sub
                 Else
                     TxtGridServico(Index + 1) = TblCons("Nome")
                     SQL = "SELECT * FROM CadServico " + Chr(13)
                     SQL = SQL + "WHERE Produto = " + MSqlStr(TxtGridServico(0))
                     Set TblConsServico = AbreTabela.SqlSELECT(SQL)
                     If TblConsServico.EOF Then
                        MsgBox "Serviço Não Cadastrado no Detalhamento do Cadastro de Serviços", vbExclamation, "Atenção !!!"
                        TxtGridServico(Index).SetFocus
                        Set TblConsServico = Nothing
                        Exit Sub
                     Else
                        Texto = MTexto(TblConsServico("Detalhamento"), 80, , True)
                        TxtGridServico(8) = MTexto_Lin(1)
                        TxtGridServico(9) = MTexto_Lin(2)
                        TxtGridServico(10) = MTexto_Lin(3)
                        TxtGridServico(11) = MTexto_Lin(4)
                     End If
                     If MVal(TxtGridServico(4)) = 0 Then TxtGridServico(4) = MFormat(TblConsServico("VendaVista"), "999999#.##")
                     Set TblConsTipo = Nothing
                 End If
             End If
             Set TblCons = Nothing
             Set TblConsServico = Nothing
             ChaveDecreto = Vinculo_DepartamentoServ(TxtGridServico(0), TxtDataPedido, True)
             '********************************************************************************************************************
             SQL = " SELECT IssSituacao,IssBase,IssAliquota FROM LivDepartamentoServ "
             SQL = SQL + " WHERE Chave = " + MSqlStr(ChaveDecreto)
             Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
             If Not (TblConsDecreto.EOF) Then
                 If TblConsDecreto("IssSituacao") = UCase("TR") Then
                     AliquotaIss = TblConsDecreto("IssAliquota") * TblConsDecreto("IssBase") / 100
                     TxtGridServico(7) = MFormat(AliquotaIss, "99#,##")
                 Else
                     TxtGridServico(7) = MFormat(0, "99#,##")
                 End If
             End If
             Set TblConsDecreto = Nothing
             
             If TxtGridServico(2) = "" Then TxtGridServico(2) = "00:00"
             If TxtGridServico(3) = "" Then TxtGridServico(3) = "1"
        End If
        If Index = 0 Or Index = 3 Or Index = 4 Or Index = 5 Then
            VrTotal = (MVal(TxtGridServico(3)) * MVal(TxtGridServico(4))) - MVal(TxtGridServico(5))
            TxtGridServico(6) = MFormat(VrTotal, "999999999999#,##")
        End If
    End If
End Sub
Private Sub AjustarFiscais()
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM VendaPedido WHERE Empresa = " + MSqlStr(EmpresaBasica) + " ORDER BY Registro"
    Set TblVendaPedido = AbreTabela.SqlSELECT(SQL)
    TblVendaPedido.MoveFirst
    While Not (TblVendaPedido.EOF)
        Ler_Tabela
        '************************************************************************************************************************
        SQL = "DELETE VendaPedidoFiscais WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaPedidoFiscais "
        SQL = SQL + " SELECT * FROM VendaPedidoFiscaisTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        TblVendaPedido.MoveNext
    Wend
    Set TblVendaPedido = Nothing
End Sub
Private Sub AjustarCalculos()
    GeradoDireto = True
    Opcao = "A"
    SQL = "SELECT Registro FROM VendaPedido WHERE ConferidoOk = " + MSqlStr("T") + " ORDER BY Registro"
    Set TblVendaPedido = AbreTabela.SqlSELECT(SQL)
    If Not (TblVendaPedido.EOF) Then
        TblVendaPedido.MoveFirst
        While Not (TblVendaPedido.EOF)
            Ler_Tabela
            '********************************************************************************************************************
            If TxtIpi = "" Then TxtIpi = "0"
            If TxtIcms = "" Then TxtIcms = "0"
            If TxtOutrosDescontos = "" Then TxtOutrosDescontos = "0"
            If TxtSegFrete = "" Then TxtSegFrete = "0"
            If TxtDesconto = "" Then TxtDesconto = "0"
            If TxtDespAces = "" Then TxtDespAces = "0"
            If TxtOutrosDescontos = "" Then TxtOutrosDescontos = "0"
            If TxtBaseIpi = "" Then TxtBaseIpi = "0"
            If TxtBaseIcms = "" Then TxtBaseIcms = "0"
            If TxtBaseIcmsSt = "" Then TxtBaseIcmsSt = "0"
            If TxtIcmsSt = "" Then TxtIcmsSt = "0"
            If TxtBaseIcmsDevSt = "" Then TxtBaseIcmsDevSt = "0"
            If TxtIcmsDevSt = "" Then TxtIcmsDevSt = "0"
            If TxtVrServicos = "" Then TxtVrServicos = "0"
            If TxtVrIss = "" Then TxtVrIss = "0"
            If TxtValorContabil = "" Then TxtValorContabil = "0"
            If TxtValorTotal = "" Then TxtValorTotal = "0"
            If TxtValorGlobal = "" Then TxtValorGlobal = "0"
            If TxtPesoLiquido = "" Then TxtPesoLiquido = "0"
            If TxtPesoBruto = "" Then TxtPesoBruto = "0"
            If TxtVolume = "" Then TxtVolume = "0"
            If TxtLocal = "" Then TxtLocal = "00"
            If TxtFormaPgto = "" Then TxtFormaPgto = "00"
            '********************************************************************************************************************
            TxtContabilCalcular = "X"
            TxtFiscaisCalcular = "X"
            TxtConferidoOk = "X"
            DoEvents
            '********************************************************************************************************************
            Opcao = "A"
            Gravar.Caption = "&Alterar"
            '********************************************************************************************************************
            Calcular
            Gravar_Tabela
            '********************************************************************************************************************
            TblVendaPedido.MoveNext
        Wend
        Set TblVendaPedido = Nothing
        Exit Sub
    End If
    Set TblVendaPedido = Nothing
    GeradoDireto = False
End Sub
Private Sub AjustarNumeracaoNf()
    Me.Show
    DoEvents
    SQL = "SELECT Registro, Nota, Serie,Empresa FROM VendaPedido" + Chr(13)
    SQL = SQL + " WHERE (Nota,Serie,Empresa) IN" + Chr(13)
    SQL = SQL + " (SELECT Nota,Serie,Empresa" + Chr(13)
    SQL = SQL + " FROM  VendaPedido" + Chr(13)
    SQL = SQL + " GROUP BY Nota,Serie,Empresa" + Chr(13)
    SQL = SQL + " HAVING COUNT(*) >1)" + Chr(13)
    SQL = SQL + " ORDER BY Empresa,Nota, Serie"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        If Ac <> TblCons("Nota") + TblCons("Serie") + TblCons("Empresa") Then
            TblCons.MoveNext
            SQL = "UPDATE VendaPedido SET Serie = 'UN' WHERE Registro = '" + TblCons("Registro") + "'" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            Ac = TblCons("Nota") + TblCons("Serie") + TblCons("Empresa")
            Me.Caption = Ac
            DoEvents
        End If
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    End
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    '****************************************************************************************************************************
    ControlFormOk = False
    '****************************************************************************************************************************
    On Error GoTo 1000
    '****************************************************************************************************************************
    Limpa_Campos
    '****************************************************************************************************************************
    ToolTip.Destroy
    '****************************************************************************************************************************
    Transfer = ""
    '****************************************************************************************************************************
    FlagVendaPedidoFicha = False
    '****************************************************************************************************************************
1000
End Sub
