VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUPROGRESS.OCX"
Begin VB.Form FrmLivCiapCaf 
   Caption         =   "Cadastro de Bens com Crédito de Icms para Compensação do CIAP"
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
   Icon            =   "FrmLivCiapCaf.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FrmPrincipal 
      Height          =   5925
      Left            =   60
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4515
         Left            =   150
         TabIndex        =   1
         Top             =   270
         Width           =   11055
         _ExtentX        =   19500
         _ExtentY        =   7964
         _Version        =   393216
         Tabs            =   4
         TabsPerRow      =   4
         TabHeight       =   520
         TabCaption(0)   =   "Cadastro"
         TabPicture(0)   =   "FrmLivCiapCaf.frx":030A
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "FraCadastroPrincipal"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Componentes"
         TabPicture(1)   =   "FrmLivCiapCaf.frx":0326
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FraComponentePrincipal"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Deduções"
         TabPicture(2)   =   "FrmLivCiapCaf.frx":0342
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "FraItemPrincipal"
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "Movimentações"
         TabPicture(3)   =   "FrmLivCiapCaf.frx":035E
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "ListaComponente"
         Tab(3).Control(1)=   "FraMovPrincipal"
         Tab(3).ControlCount=   2
         Begin VB.Frame FraMovPrincipal 
            Caption         =   "FraMovPrincipal"
            Height          =   3105
            Left            =   -74700
            TabIndex        =   84
            Top             =   1320
            Width           =   10500
            Begin VB.Frame FraMov 
               Caption         =   "FraMov"
               Height          =   2800
               Left            =   100
               TabIndex        =   85
               Top             =   150
               Width           =   10300
               Begin VB.CommandButton CmdMovLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivCiapCaf.frx":037A
                  Style           =   1  'Graphical
                  TabIndex        =   95
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdMovNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivCiapCaf.frx":0C44
                  Style           =   1  'Graphical
                  TabIndex        =   94
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdMovPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivCiapCaf.frx":150E
                  Style           =   1  'Graphical
                  TabIndex        =   93
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdMovFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivCiapCaf.frx":1DD8
                  Style           =   1  'Graphical
                  TabIndex        =   92
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.Frame FraMovBase 
                  Caption         =   "FraMovBase"
                  Height          =   2100
                  Left            =   680
                  TabIndex        =   86
                  Top             =   120
                  Width           =   9500
                  Begin VB.Frame FraMovNavega 
                     Caption         =   "FraMovNavega"
                     Height          =   1845
                     Left            =   150
                     TabIndex        =   87
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridMov 
                        Bindings        =   "FrmLivCiapCaf.frx":26A2
                        Height          =   1425
                        Left            =   100
                        TabIndex        =   88
                        Top             =   240
                        Width           =   19980
                        _ExtentX        =   35243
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
                        ColumnCount     =   12
                        BeginProperty Column00 
                           DataField       =   "Sequencia"
                           Caption         =   "Sequencia"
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
                           DataField       =   "Empresa"
                           Caption         =   "Emp"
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
                        BeginProperty Column03 
                           DataField       =   "Tipo"
                           Caption         =   "Tp"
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
                           DataField       =   "Descricao"
                           Caption         =   "Descricao"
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
                        BeginProperty Column06 
                           DataField       =   "Parcela"
                           Caption         =   "Parc"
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
                           DataField       =   "Inicial"
                           Caption         =   "Inicial"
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
                           DataField       =   "Debito"
                           Caption         =   "Debito"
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
                           DataField       =   "Credito"
                           Caption         =   "Credito"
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
                           DataField       =   "Final"
                           Caption         =   "Final"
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
                           DataField       =   "Observacao"
                           Caption         =   "Observação"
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
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   404,787
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   404,787
                           EndProperty
                           BeginProperty Column04 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   3000,189
                           EndProperty
                           BeginProperty Column05 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   705,26
                           EndProperty
                           BeginProperty Column06 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   404,787
                           EndProperty
                           BeginProperty Column07 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column08 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column09 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column10 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column11 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   7994,835
                           EndProperty
                        EndProperty
                     End
                  End
               End
               Begin VB.Frame FraMovBotao 
                  Height          =   400
                  Left            =   645
                  TabIndex        =   89
                  Top             =   2300
                  Width           =   1665
                  Begin Threed.SSCommand CmdMov 
                     Height          =   300
                     Index           =   2
                     Left            =   60
                     TabIndex        =   90
                     ToolTipText     =   "Classificar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivCiapCaf.frx":26BA
                  End
               End
               Begin VB.HScrollBar ScrollMov 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2700
                  Max             =   6010
                  SmallChange     =   600
                  TabIndex        =   91
                  Top             =   2340
                  Width           =   7400
               End
               Begin MSComctlLib.Slider CmdMovScroll 
                  Height          =   1335
                  Left            =   450
                  TabIndex        =   96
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
         Begin VB.ListBox ListaComponente 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   885
            Left            =   -74850
            TabIndex        =   83
            ToolTipText     =   "Click para Verificar Movimento"
            Top             =   480
            Width           =   10755
         End
         Begin VB.Frame FraItemPrincipal 
            Caption         =   "FraItemPrincipal"
            Height          =   3105
            Left            =   -74700
            TabIndex        =   63
            Top             =   700
            Width           =   10500
            Begin VB.Frame FraItem 
               Caption         =   "FraItem"
               Height          =   2800
               Left            =   120
               TabIndex        =   64
               Top             =   150
               Width           =   10300
               Begin VB.CommandButton CmdItemLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivCiapCaf.frx":2C54
                  Style           =   1  'Graphical
                  TabIndex        =   81
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivCiapCaf.frx":351E
                  Style           =   1  'Graphical
                  TabIndex        =   80
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivCiapCaf.frx":3DE8
                  Style           =   1  'Graphical
                  TabIndex        =   79
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivCiapCaf.frx":46B2
                  Style           =   1  'Graphical
                  TabIndex        =   78
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.Frame FraItemBase 
                  Caption         =   "FraItemBase"
                  Height          =   2100
                  Left            =   680
                  TabIndex        =   65
                  Top             =   120
                  Width           =   9500
                  Begin VB.Frame FraItemDados 
                     Caption         =   "                                                                                           FraItemDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   68
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        TabIndex        =   69
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   645
                        TabIndex        =   70
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   930
                        TabIndex        =   71
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   1215
                        TabIndex        =   72
                        Top             =   0
                        Width           =   280
                     End
                  End
                  Begin VB.Frame FraItemNavega 
                     Caption         =   "FraItemNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   66
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridItem 
                        Bindings        =   "FrmLivCiapCaf.frx":4F7C
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   67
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
                           DataField       =   "MesAno"
                           Caption         =   "Mes/Ano"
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
                           DataField       =   "Fator"
                           Caption         =   "Fator"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,00000000"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column02 
                           DataField       =   "Base"
                           Caption         =   "Base"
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
                           DataField       =   "ValorCreditadoOk"
                           Caption         =   "Valor Creditado"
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
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1500,095
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1604,976
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1604,976
                           EndProperty
                        EndProperty
                     End
                  End
               End
               Begin VB.Frame FraItemBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   73
                  Top             =   2300
                  Width           =   1300
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   74
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivCiapCaf.frx":4F94
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   75
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivCiapCaf.frx":52AE
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   76
                     ToolTipText     =   "Classificar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivCiapCaf.frx":5408
                  End
               End
               Begin VB.HScrollBar ScrollItem 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2700
                  Max             =   6010
                  SmallChange     =   600
                  TabIndex        =   77
                  Top             =   2340
                  Width           =   7400
               End
               Begin MSComctlLib.Slider CmdItemScroll 
                  Height          =   1335
                  Left            =   450
                  TabIndex        =   82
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
         Begin VB.Frame FraComponentePrincipal 
            Caption         =   "FraComponentePrincipal"
            Height          =   3105
            Left            =   -74700
            TabIndex        =   29
            Top             =   700
            Width           =   10500
            Begin VB.Frame FraComponente 
               Caption         =   "FraComponente"
               Height          =   2800
               Left            =   100
               TabIndex        =   30
               Top             =   150
               Width           =   10300
               Begin VB.HScrollBar ScrollComponente 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2700
                  Max             =   6010
                  SmallChange     =   600
                  TabIndex        =   57
                  Top             =   2340
                  Width           =   7400
               End
               Begin VB.Frame FraComponenteBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   52
                  Top             =   2300
                  Width           =   1300
                  Begin Threed.SSCommand CmdComponente 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   53
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivCiapCaf.frx":59A2
                  End
                  Begin Threed.SSCommand CmdComponente 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   54
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivCiapCaf.frx":5CBC
                  End
                  Begin Threed.SSCommand CmdComponente 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   55
                     ToolTipText     =   "Classificar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivCiapCaf.frx":5E16
                  End
                  Begin Threed.SSCommand CmdComponente 
                     Height          =   300
                     Index           =   3
                     Left            =   870
                     TabIndex        =   56
                     ToolTipText     =   "Importar todos compomentes do Patrimonio"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivCiapCaf.frx":63B0
                  End
               End
               Begin VB.Frame FraComponenteBase 
                  Caption         =   "FraComponenteBase"
                  Height          =   2100
                  Left            =   680
                  TabIndex        =   31
                  Top             =   120
                  Width           =   9500
                  Begin VB.Frame FraComponenteNavega 
                     Caption         =   "FraComponenteNavega"
                     Height          =   1250
                     Left            =   90
                     TabIndex        =   32
                     Top             =   210
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridComponente 
                        Bindings        =   "FrmLivCiapCaf.frx":650A
                        Height          =   1425
                        Left            =   100
                        TabIndex        =   33
                        Top             =   255
                        Width           =   24270
                        _ExtentX        =   42810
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
                        ColumnCount     =   17
                        BeginProperty Column00 
                           DataField       =   "Sequencia"
                           Caption         =   "Sequencia"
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
                           DataField       =   "DataEntrada"
                           Caption         =   "Data Entrada"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "Dd/MM/YYYY"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   3
                           EndProperty
                        EndProperty
                        BeginProperty Column02 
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
                        BeginProperty Column03 
                           DataField       =   "NomeProduto"
                           Caption         =   "Nome Produto"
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
                           DataField       =   "Fornecedor"
                           Caption         =   "Fornecedor"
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
                           DataField       =   "NomeFornecedor"
                           Caption         =   "Nome Fornecedor"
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
                           DataField       =   "Documento"
                           Caption         =   "Documento"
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
                           DataField       =   "Modelo"
                           Caption         =   "Mod"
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
                           DataField       =   "Serie"
                           Caption         =   "Ser"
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
                           DataField       =   "ChaveNfe"
                           Caption         =   "Chave Nfe"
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
                           DataField       =   "ItemNf"
                           Caption         =   "Item"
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
                        BeginProperty Column11 
                           DataField       =   "ValorCredito"
                           Caption         =   "Valor Credito"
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
                           DataField       =   "ValorCreditoSt"
                           Caption         =   "Credito ST"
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
                           DataField       =   "ValorCreditoCt"
                           Caption         =   "Credito CT"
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
                           DataField       =   "ValorCreditoDa"
                           Caption         =   "Credito DA"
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
                           DataField       =   "ValorIcmsDifal"
                           Caption         =   "Icms Difal"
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
                        BeginProperty Column16 
                           DataField       =   "Parcela"
                           Caption         =   "Parc"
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
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   705,26
                           EndProperty
                           BeginProperty Column03 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   3000,189
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   900,284
                           EndProperty
                           BeginProperty Column05 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   3000,189
                           EndProperty
                           BeginProperty Column06 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   900,284
                           EndProperty
                           BeginProperty Column07 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   404,787
                           EndProperty
                           BeginProperty Column08 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   345,26
                           EndProperty
                           BeginProperty Column09 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   4394,835
                           EndProperty
                           BeginProperty Column10 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   345,26
                           EndProperty
                           BeginProperty Column11 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column12 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column13 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column14 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column15 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column16 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   404,787
                           EndProperty
                        EndProperty
                     End
                  End
                  Begin VB.Frame FraComponenteDados 
                     Caption         =   "                                                                                           FraComponenteDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   34
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridComponente 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   15
                        Left            =   3300
                        TabIndex        =   50
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridComponente 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   16
                        Left            =   3500
                        TabIndex        =   51
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridComponente 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   14
                        Left            =   3100
                        TabIndex        =   49
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridComponente 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   13
                        Left            =   2900
                        TabIndex        =   48
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridComponente 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   12
                        Left            =   2700
                        TabIndex        =   47
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridComponente 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   11
                        Left            =   2500
                        TabIndex        =   46
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridComponente 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   10
                        Left            =   2300
                        TabIndex        =   45
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridComponente 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   9
                        Left            =   2100
                        TabIndex        =   44
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridComponente 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   8
                        Left            =   1900
                        TabIndex        =   43
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridComponente 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   7
                        Left            =   1700
                        TabIndex        =   42
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridComponente 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   6
                        Left            =   1500
                        TabIndex        =   41
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridComponente 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   5
                        Left            =   1300
                        TabIndex        =   40
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridComponente 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   4
                        Left            =   1100
                        TabIndex        =   39
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridComponente 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   3
                        Left            =   900
                        TabIndex        =   38
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridComponente 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   2
                        Left            =   700
                        TabIndex        =   37
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridComponente 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   1
                        Left            =   500
                        TabIndex        =   36
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridComponente 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   0
                        Left            =   300
                        TabIndex        =   35
                        Top             =   0
                        Width           =   200
                     End
                  End
               End
               Begin VB.CommandButton CmdComponenteFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivCiapCaf.frx":6522
                  Style           =   1  'Graphical
                  TabIndex        =   58
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdComponentePrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivCiapCaf.frx":6DEC
                  Style           =   1  'Graphical
                  TabIndex        =   59
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdComponenteNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivCiapCaf.frx":76B6
                  Style           =   1  'Graphical
                  TabIndex        =   60
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdComponenteLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivCiapCaf.frx":7F80
                  Style           =   1  'Graphical
                  TabIndex        =   61
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin MSComctlLib.Slider CmdComponenteScroll 
                  Height          =   1335
                  Left            =   450
                  TabIndex        =   62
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
         Begin VB.Frame FraCadastroPrincipal 
            Height          =   4035
            Left            =   90
            TabIndex        =   2
            Top             =   390
            Width           =   10845
            Begin VB.TextBox TxtValorIcmsDifal 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   8595
               MaxLength       =   16
               TabIndex        =   109
               Top             =   2190
               Width           =   1920
            End
            Begin VB.TextBox TxtValorCreditoDA 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   8600
               MaxLength       =   16
               TabIndex        =   22
               Top             =   1860
               Width           =   1920
            End
            Begin VB.TextBox TxtValorCreditoCT 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   8600
               MaxLength       =   16
               TabIndex        =   20
               Top             =   1560
               Width           =   1920
            End
            Begin VB.TextBox TxtValorCreditoST 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   8600
               MaxLength       =   16
               TabIndex        =   18
               Top             =   1260
               Width           =   1920
            End
            Begin VB.TextBox TxtDataEscrituracao 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   5445
               MaxLength       =   10
               TabIndex        =   12
               Top             =   1200
               Width           =   1200
            End
            Begin VB.TextBox TxtClassificacao 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1600
               MaxLength       =   13
               TabIndex        =   26
               Top             =   1590
               Width           =   1950
            End
            Begin VB.TextBox TxtParcela 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1600
               TabIndex        =   14
               Top             =   1980
               Width           =   660
            End
            Begin VB.TextBox TxtEmpresa 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1600
               Locked          =   -1  'True
               MaxLength       =   2
               TabIndex        =   7
               Top             =   840
               Width           =   420
            End
            Begin VB.TextBox TxtRegistro 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1600
               MaxLength       =   10
               TabIndex        =   4
               Top             =   450
               Width           =   1200
            End
            Begin VB.TextBox TxtObservacao 
               Height          =   1065
               Left            =   1600
               MaxLength       =   255
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   28
               Top             =   2900
               Width           =   9000
            End
            Begin VB.TextBox TxtValorCredito 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   8600
               MaxLength       =   16
               TabIndex        =   16
               Top             =   960
               Width           =   1920
            End
            Begin VB.TextBox TxtDataEntrada 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1600
               MaxLength       =   10
               TabIndex        =   10
               Top             =   1200
               Width           =   1200
            End
            Begin VB.Label LblCodigo 
               AutoSize        =   -1  'True
               Caption         =   "<<<< APENAS 24 ou 48 PARCELAS"
               ForeColor       =   &H000000FF&
               Height          =   210
               Index           =   1
               Left            =   2430
               TabIndex        =   111
               Top             =   2040
               Width           =   2580
            End
            Begin VB.Label LblValorIcmsDifal 
               AutoSize        =   -1  'True
               Caption         =   "&Valor IcmsDifal :"
               Height          =   210
               Left            =   7200
               TabIndex        =   110
               Top             =   2190
               Width           =   1170
            End
            Begin VB.Label LblTotalCredito 
               Alignment       =   1  'Right Justify
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   285
               Left            =   8600
               TabIndex        =   24
               Top             =   2520
               Width           =   1920
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               Caption         =   "Total Crédito  :"
               Height          =   210
               Left            =   7200
               TabIndex        =   23
               Top             =   2520
               Width           =   1035
            End
            Begin VB.Label LblValorCreditoDA 
               AutoSize        =   -1  'True
               Caption         =   "&Valor Credito DA :"
               Height          =   210
               Left            =   7200
               TabIndex        =   21
               Top             =   1860
               Width           =   1305
            End
            Begin VB.Label LblValorCreditoCT 
               AutoSize        =   -1  'True
               Caption         =   "&Valor Credito CT :"
               Height          =   210
               Left            =   7200
               TabIndex        =   19
               Top             =   1560
               Width           =   1275
            End
            Begin VB.Label LblValorCreditoST 
               AutoSize        =   -1  'True
               Caption         =   "&Valor Credito ST :"
               Height          =   210
               Left            =   7200
               TabIndex        =   17
               Top             =   1260
               Width           =   1275
            End
            Begin VB.Label LblDataEcrituracao 
               AutoSize        =   -1  'True
               Caption         =   "&Data Escrituração :"
               Height          =   210
               Left            =   3950
               TabIndex        =   11
               Top             =   1200
               Width           =   1380
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "&Classificação :"
               Height          =   210
               Left            =   350
               TabIndex        =   25
               Top             =   1590
               Width           =   1065
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               Caption         =   "&Parcela :"
               Height          =   210
               Left            =   350
               TabIndex        =   13
               Top             =   1980
               Width           =   630
            End
            Begin VB.Label LblEmpresa 
               AutoSize        =   -1  'True
               Caption         =   "&Empresa :"
               Height          =   210
               Left            =   350
               TabIndex        =   6
               Top             =   840
               Width           =   720
            End
            Begin VB.Label LblEmpresaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2050
               TabIndex        =   8
               Top             =   840
               Width           =   4605
            End
            Begin VB.Label LblRegistro 
               AutoSize        =   -1  'True
               Caption         =   "&Registro-CAF :"
               Height          =   210
               Left            =   350
               TabIndex        =   3
               Top             =   450
               Width           =   1065
            End
            Begin VB.Label LblRegistroDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2880
               TabIndex        =   5
               Top             =   450
               Width           =   5895
            End
            Begin VB.Label LblObservacao 
               AutoSize        =   -1  'True
               Caption         =   "&Função do Bem :"
               Height          =   210
               Left            =   345
               TabIndex        =   27
               Top             =   2895
               Width           =   1215
            End
            Begin VB.Label LblValorCredito 
               AutoSize        =   -1  'True
               Caption         =   "&Valor Credito :"
               Height          =   210
               Left            =   7200
               TabIndex        =   15
               Top             =   960
               Width           =   1035
            End
            Begin VB.Label LblDataEntrada 
               AutoSize        =   -1  'True
               Caption         =   "&Data Entrada :"
               Height          =   210
               Left            =   350
               TabIndex        =   9
               Top             =   1200
               Width           =   1020
            End
         End
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   97
         Top             =   5100
         Width           =   10485
         _Version        =   65536
         _ExtentX        =   18494
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   240
         TabIndex        =   98
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCiapCaf.frx":884A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   99
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCiapCaf.frx":8F9C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   100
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
         TabIndex        =   101
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCiapCaf.frx":96EE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   102
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCiapCaf.frx":9E40
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   103
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmLivCiapCaf.frx":A592
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   5535
         TabIndex        =   104
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   315
         Left            =   7360
         TabIndex        =   105
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   120
         Top             =   5520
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
         Left            =   570
         Top             =   5460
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
               Picture         =   "FrmLivCiapCaf.frx":AB2C
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCiapCaf.frx":AE48
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCiapCaf.frx":B164
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCiapCaf.frx":B480
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCiapCaf.frx":BD5C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCiapCaf.frx":C078
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCiapCaf.frx":C4CC
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCiapCaf.frx":C920
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCiapCaf.frx":CC3C
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCiapCaf.frx":CF56
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10710
         TabIndex        =   107
         ToolTipText     =   "Efetivar"
         Top             =   5100
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivCiapCaf.frx":D4F0
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   240
         Left            =   150
         Top             =   5640
         Visible         =   0   'False
         Width           =   10425
         _ExtentX        =   18389
         _ExtentY        =   423
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   255
         Picture         =   "FrmLivCiapCaf.frx":DDCA
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
      End
      Begin VB.Label LblNavegacao 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   180
         TabIndex        =   108
         Top             =   4770
         Width           =   10875
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   106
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
         NumButtons      =   13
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
            Key             =   "CmdCalcular"
            Object.ToolTipText     =   "Importar e Calcular"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSobre"
            Object.ToolTipText     =   "Informações Operacionais"
            ImageIndex      =   9
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmLivCiapCaf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblLivCiapCaf As Recordset
Dim TblLivCiapCafAux As Recordset
Dim Empresa As String
Dim TabelaCriada As String
Dim DiretoCaf As Boolean
'************************************************* COMPONENTE *******************************************************************
Dim ColunaComponenteSel As String
Dim WithEvents TblGridLivCiapComponente As Recordset
Attribute TblGridLivCiapComponente.VB_VarHelpID = -1
'********************************************************************************************************************************
'************************************************* ITEM *************************************************************************
'********************************************************************************************************************************
Dim ColunaItemSel As String
Dim WithEvents TblGridLivCiapCafItem As Recordset
Attribute TblGridLivCiapCafItem.VB_VarHelpID = -1
'************************************************* MOV **************************************************************************
Dim ColunaMovSel As String
Dim WithEvents TblGridLivCiapMov As Recordset
Attribute TblGridLivCiapMov.VB_VarHelpID = -1
Dim DatasFator As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '********************************************* COMPONENTE *******************************************************************
    TabelaTmp = "LivCiapComponenteTmp"
    IndiceTmp = "Sequencia,Registro"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '********************************************* COMPONENTE *******************************************************************
    Set TblGridLivCiapComponente = New Recordset
    '********************************************* ITEM *************************************************************************
    TabelaTmp = "LivCiapCafItemTmp"
    IndiceTmp = "MesAno, Registro"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '********************************************* ITEM *************************************************************************
    Set TblGridLivCiapCafItem = New Recordset
    TabNavegacao.Tab = 0
    '********************************************* MOV **************************************************************************
    TabelaTmp = "LivCiapMovTmp"
    IndiceTmp = "Sequencia,Registro"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '********************************************* MOV **************************************************************************
    Set TblGridLivCiapMov = New Recordset
    PosicionarGrid
    Me.Show
    Ativa_Botao
    '****************************************************************************************************************************
    DiretoCaf = False
    '****************************************************************************************************************************
    If Left(Transfer, 7) = UCase("CafBens") Then
        DoEvents
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
        TxtRegistro = Right(Transfer, 10)
        DiretoCaf = True
        'TlbOpcoes.Buttons(1).visibled = False
        TlbOpcoes.Buttons(2).Visible = False
        TlbOpcoes.Buttons(3).Visible = False
        TlbOpcoes.Buttons(4).Visible = False
        TlbOpcoes.Buttons(5).Visible = False
        TlbOpcoes.Buttons(6).Visible = False
        TlbOpcoes.Buttons(7).Visible = False
        TlbOpcoes.Buttons(9).Visible = False
        TlbOpcoes.Buttons(11).Visible = False
    End If
    '****************************************************************************************************************************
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
    TabNavegacao.Enabled = False
    '****************************************************************************************************************************
    '                    HELP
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
    TlbOpcoes.Buttons(11).Enabled = True
    Gravar.Caption = ""
    Gravar.Visible = True
    Gravar.Enabled = False
    Gravar.Enabled = False
    Primeiro.Visible = False
    Anterior.Visible = False
    Proximo.Visible = False
    Ultimo.Visible = False
    Navega.Visible = False
    OptEmpresa.Visible = False
    OptRegistro.Visible = False
    OptEmpresa.Value = False
    OptRegistro.Value = False
    Limpa_Campos
    Desativa_Campos
End Sub
Private Sub Desativa_Botao()
    TabNavegacao.Enabled = True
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
    Limpa_Campos
End Sub
Private Sub Ativa_Campos()
    If DiretoCaf = True Then Unload Me: Exit Sub
    TxtEmpresa.Enabled = True
    TxtRegistro.Enabled = True
    TxtDataEntrada.Enabled = True
    TxtDataEscrituracao.Enabled = True
    TxtValorCredito.Enabled = True
    TxtValorCreditoST.Enabled = True
    TxtValorCreditoCT.Enabled = True
    TxtValorCreditoDA.Enabled = True
    TxtValorIcmsDifal.Enabled = True
    TxtClassificacao.Enabled = True
    TxtParcela.Enabled = True
    TxtObservacao.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtEmpresa.Enabled = False
    TxtRegistro.Enabled = False
    TxtDataEntrada.Enabled = False
    TxtDataEscrituracao.Enabled = False
    TxtValorCredito.Enabled = False
    TxtValorCreditoST.Enabled = False
    TxtValorCreditoCT.Enabled = False
    TxtValorCreditoDA.Enabled = False
    TxtValorIcmsDifal.Enabled = False
    TxtClassificacao.Enabled = False
    TxtParcela.Enabled = False
    TxtObservacao.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblLivCiapCaf.EOF Or TblLivCiapCaf.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM LivCiapCaf WHERE Registro = " + MSqlStr(TblLivCiapCaf("Registro"))
    Set TblLivCiapCafAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivCiapCafAux("Empresa"))) Then TxtEmpresa = Trim(TblLivCiapCafAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblLivCiapCafAux("Registro"))) Then TxtRegistro = Trim(TblLivCiapCafAux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblLivCiapCafAux("DataEntrada"))) Then TxtDataEntrada = Trim(TblLivCiapCafAux("DataEntrada")) Else TxtDataEntrada = ""
    If Not (IsNull(TblLivCiapCafAux("DataEscrituracao"))) Then TxtDataEscrituracao = Trim(TblLivCiapCafAux("DataEscrituracao")) Else TxtDataEscrituracao = ""
    If Not (IsNull(TblLivCiapCafAux("ValorCredito"))) Then TxtValorCredito = MFormat(TblLivCiapCafAux("ValorCredito"), "999999999999#,##")
    If Not (IsNull(TblLivCiapCafAux("ValorCreditoSt"))) Then TxtValorCreditoST = MFormat(TblLivCiapCafAux("ValorCreditoSt"), "999999999999#,##")
    If Not (IsNull(TblLivCiapCafAux("ValorCreditoCt"))) Then TxtValorCreditoCT = MFormat(TblLivCiapCafAux("ValorCreditoCt"), "999999999999#,##")
    If Not (IsNull(TblLivCiapCafAux("ValorCreditoDa"))) Then TxtValorCreditoDA = MFormat(TblLivCiapCafAux("ValorCreditoDa"), "999999999999#,##")
    If Not (IsNull(TblLivCiapCafAux("ValorIcmsDifal"))) Then TxtValorIcmsDifal = MFormat(TblLivCiapCafAux("ValorIcmsDifal"), "999999999999#,##")
    If Not (IsNull(TblLivCiapCafAux("Classificacao"))) Then TxtClassificacao = Trim(TblLivCiapCafAux("Classificacao")) Else TxtClassificacao = ""
    If Not (IsNull(TblLivCiapCafAux("Parcela"))) Then TxtParcela = Trim(TblLivCiapCafAux("Parcela")) Else TxtParcela = ""
    If Not (IsNull(TblLivCiapCafAux("Observacao"))) Then TxtObservacao = Trim(TblLivCiapCafAux("Observacao")) Else TxtObservacao = ""
    CalcularCredito
    DescricaoRegistro
    DescricaoEmpresa
    Empresa = TxtEmpresa
    DispLblNavegacao
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DisplayComponente
    '****************************************************************************************************************************
    DisplayItem
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtRegistro.Text Then Exit Sub
    TabelaCriada = TxtRegistro.Text
    '********************************************* COMPONENTE *******************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivCiapComponenteTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivCiapComponenteTmp AS" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivCiapComponente " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraComponenteDados.Enabled = True
    Else
        FraComponenteDados.Enabled = False
    End If
    '********************************************* ITEM *************************************************************************
    SQL = "DELETE LivCiapCafItemTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivCiapCafItemTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivCiapCafItem " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro.Text)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraItemDados.Enabled = True
    Else
        FraItemDados.Enabled = False
    End If
End Sub
Private Sub ListaComponente_Click()

    '****************************************************************************************************************************
    SQL = "SELECT NVL(CiapInicialParcela,'01') AS Parcela  FROM CafBens WHERE Registro = " + MSqlStr(TxtRegistro) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCafBensParc = AbreTabela.SqlSELECT(SQL)
    CiapInicialParcela = MVal(TblCafBensParc("Parcela"))
    Set TblCafBensParc = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT ROWID AS ID,TO_CHAR(Data,'MMRRRR') AS MesAno" + Chr(13)
    SQL = SQL + " FROM LivCiapMov " + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro.Text) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Componente = " + MSqlStr(Left(ListaComponente.List(ListaComponente.ListIndex), 10)) + Chr(13)
    SQL = SQL + " AND   (Produto  = " + MSqlStr(Mid(ListaComponente.List(ListaComponente.ListIndex), 12, 7)) + Chr(13)
    SQL = SQL + "        or Produto = " + MSqlStr("00000-0") + ")" + Chr(13)
    SQL = SQL + " ORDER BY Data"
    Set TblLivCiapMovParc = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivCiapMovParc.EOF) Then
       TblLivCiapMovParc.MoveFirst
       Ac = TblLivCiapMovParc("MesAno")
       While Not (TblLivCiapMovParc.EOF)
            If Ac <> TblLivCiapMovParc("MesAno") Then
               Ac = TblLivCiapMovParc("MesAno")
               CiapInicialParcela = CiapInicialParcela + 1
            End If
            SQL = " UPDATE LivCiapMov SET" + Chr(13)
            SQL = SQL + " Parcela = " + MSqlStr(PFormat(CiapInicialParcela, "##")) + Chr(13)
            SQL = SQL + " WHERE ROWID = " + MSqlStr(TblLivCiapMovParc("ID"))
            AbreTabela.SqlSELECT (SQL)
            TblLivCiapMovParc.MoveNext
       Wend
    End If
    Set TblLivCiapMovParc = Nothing
    '********************************************* MOV **************************************************************************
    SQL = "DELETE LivCiapMovTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivCiapMovTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM LivCiapMov " + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro.Text) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Componente = " + MSqlStr(Left(ListaComponente.List(ListaComponente.ListIndex), 10)) + Chr(13)
    SQL = SQL + " AND   (Produto  = " + MSqlStr(Mid(ListaComponente.List(ListaComponente.ListIndex), 12, 7)) + Chr(13)
    SQL = SQL + "        or Produto = " + MSqlStr("00000-0") + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DisplayMov
End Sub
Private Sub DispLblNavegacao()
    If TxtEmpresa <> "" Then
        LblNavegacao = TxtRegistro + " " + LblRegistroDescricao + " " + TxtDataEntrada
        LblNavegacao.Visible = True
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtRegistro = "" Then Exit Sub
    For A = 0 To 16
        TxtGridComponente(A) = ""
    Next A
    Botao_Gravar
End Sub
Private Sub AjustaParcelas()
    '*****************************************************************************************************************************
    Titulo = Me.Caption
    '*****************************************************************************************************************************
    Me.Caption = Titulo + " - AJUSTANDO PARCELAS ...": DoEvents
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    SQL = " SELECT Registro, NVL(CiapInicialParcela,'01') AS Parcela" + Chr(13)
    SQL = SQL + " FROM CafBens" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    If Opcao = "I" Or Opcao = "A" Then
       SQL = SQL + " AND   Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    End If
    SQL = SQL + " ORDER BY Registro"
    '*****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '*****************************************************************************************************************************
    Set TblCafBensParc = AbreTabela.SqlSELECT(SQL)
    If Not (TblCafBensParc.EOF) Then
        '*************************************************************************************************************************
        While Not (TblCafBensParc.EOF)
            '*********************************************************************************************************************
            CiapInicialParcela = MVal(TblCafBensParc("Parcela"))
            '*********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            '*********************************************************************************************************************
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " Sequencia , " + Chr(13)
            SQL = SQL + " Produto" + Chr(13)
            SQL = SQL + " FROM  LivCiapComponente" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblCafBensParc("Registro"))
            SQL = SQL + " ORDER BY LivCiapComponente.Sequencia"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    '*************************************************************************************************************
                    SQL = "SELECT ROWID AS ID,TO_CHAR(Data,'MMRRRR') AS MesAno" + Chr(13)
                    SQL = SQL + " FROM LivCiapMov " + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblCafBensParc("Registro")) + Chr(13)
                    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + " AND   Componente = " + MSqlStr(TblCons("Sequencia")) + Chr(13)
                    SQL = SQL + " AND   (Produto  = " + MSqlStr(TblCons("Produto")) + Chr(13)
                    SQL = SQL + "        or Produto = " + MSqlStr("00000-0") + ")" + Chr(13)
                    SQL = SQL + " ORDER BY Data"
                    Set TblLivCiapMovParc = AbreTabela.SqlSELECT(SQL)
                    '*************************************************************************************************************
                    If Not (TblLivCiapMovParc.EOF) Then
                        '*********************************************************************************************************
                        TblLivCiapMovParc.MoveFirst
                        '*********************************************************************************************************
                        Ac = TblLivCiapMovParc("MesAno")
                        '*********************************************************************************************************
                        While Not (TblLivCiapMovParc.EOF)
                            '*****************************************************************************************************
                            If Ac <> TblLivCiapMovParc("MesAno") Then
                                Ac = TblLivCiapMovParc("MesAno")
                                CiapInicialParcela = CiapInicialParcela + 1
                            End If
                            '*****************************************************************************************************
                            SQL = " UPDATE LivCiapMov SET" + Chr(13)
                            SQL = SQL + " Parcela = " + MSqlStr(PFormat(CiapInicialParcela, "##")) + Chr(13)
                            SQL = SQL + " WHERE ROWID = " + MSqlStr(TblLivCiapMovParc("ID"))
                            AbreTabela.SqlSELECT (SQL)
                            '*****************************************************************************************************
                            TblLivCiapMovParc.MoveNext
                            '*****************************************************************************************************
                        Wend
                        '*********************************************************************************************************
                    End If
                    '*************************************************************************************************************
                    Set TblLivCiapMovParc = Nothing
                    '*************************************************************************************************************
                    TblCons.MoveNext
                '*****************************************************************************************************************
                Wend
            '*********************************************************************************************************************
            End If
            '*********************************************************************************************************************
            Set TblCons = Nothing
            '*********************************************************************************************************************
            TblCafBensParc.MoveNext
            '*********************************************************************************************************************
        Wend
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    Set TblCafBensParc = Nothing
    '*****************************************************************************************************************************
    Termometro.Visible = False
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    Me.Caption = Titulo: DoEvents
    '*****************************************************************************************************************************
End Sub
Private Sub Gravar_Tabela()
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "#######-##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DataEntrada": CpoTxt(NCpo) = TxtDataEntrada: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "DataEscrituracao": CpoTxt(NCpo) = TxtDataEscrituracao: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorCredito": CpoTxt(NCpo) = TxtValorCredito: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorCreditoSt": CpoTxt(NCpo) = TxtValorCreditoST: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorCreditoCt": CpoTxt(NCpo) = TxtValorCreditoCT: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorCreditoDa": CpoTxt(NCpo) = TxtValorCreditoDA: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorIcmsDifal": CpoTxt(NCpo) = TxtValorIcmsDifal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Classificacao": CpoTxt(NCpo) = TxtClassificacao: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "Parcela": CpoTxt(NCpo) = TxtParcela: CpoMas(NCpo) = "99#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A255"
    NCpo = NCpo + 1: Cpo(NCpo) = "TabelaFator": CpoTxt(NCpo) = TxtParcela: CpoMas(NCpo) = "##"
    '********************************************* COMPONENTE *******************************************************************
    SQL = "DELETE LivCiapComponente WHERE Registro = " + MSqlStr(TxtRegistro.Text)
    AbreTabela.SqlSELECT (SQL)
    '********************************************* ITEM *************************************************************************
    SQL = "DELETE LivCiapCafItem WHERE Registro = " + MSqlStr(TxtRegistro.Text)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        '********************************************* MOV **************************************************************************
        SQL = "DELETE LivCiapMov WHERE Registro = " + MSqlStr(TxtRegistro.Text)
        AbreTabela.SqlSELECT (SQL)
        '********************************************* ITEM *************************************************************************
        SQL = "DELETE LivCiapCaf WHERE Registro = " + MSqlStr(TxtRegistro.Text)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO LivCiapCaf(" + Chr(13)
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
                    SQL = SQL + MSqlStr(PFormat(CpoTxt(A), CpoMas(A)))
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    SQL = SQL + MSqlStr(Left(CpoTxt(A), Val(Mid(CpoMas(A), 2))))
                End If
                If CpoMas(A) = "##/##/####" Then
                    SQL = SQL + MSqlDat(PFormat(CpoTxt(A), CpoMas(A)))
                End If
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***************************************** COMPONENTE *******************************************************************
        SQL = "INSERT INTO LivCiapComponente "
        SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_LivCiapComponenteTmp WHERE Registro = " + MSqlStr(TxtRegistro.Text)
        AbreTabela.SqlSELECT (SQL)
        '***************************************** ITEM *************************************************************************
        SQL = "INSERT INTO LivCiapCafItem "
        SQL = SQL + " SELECT * FROM LivCiapCafItemTmp WHERE Registro = " + MSqlStr(TxtRegistro.Text)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE LivCiapCaf SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    CpoDad = MSqlStr(PFormat(CpoTxt(A), CpoMas(A)))
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoDad = MSqlStr(Trim(Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))))
                End If
                If CpoMas(A) = "##/##/####" Then
                    CpoDad = MSqlDat(PFormat(CpoTxt(A), CpoMas(A)))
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
        SQL = SQL + Chr(13) + "WHERE Registro = " + MSqlStr(TxtRegistro.Text)
        AbreTabela.SqlSELECT (SQL)
        '***************************************** COMPONENTE *******************************************************************
        SQL = "INSERT INTO LivCiapComponente "
        SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_LivCiapComponenteTmp WHERE Registro = " + MSqlStr(TxtRegistro.Text)
        AbreTabela.SqlSELECT (SQL)
        '***************************************** ITEM *************************************************************************
        SQL = "INSERT INTO LivCiapCafItem "
        SQL = SQL + " SELECT * FROM LivCiapCafItemTmp WHERE Registro = " + MSqlStr(TxtRegistro.Text)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Screen.MousePointer = 0
    End If
    GoTo ExitSub
Integridade:
    If Left(Err.Description, 9) = "ORA-02292" Then
        MsErr = UCase(CStr(Mid(Err.Description, 11)))
        Ms = Mid(MsErr, InStr(MsErr, "("))
        MsgBox Ms, vbCritical, "Atenção!"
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
    '****************************************************************************************************************************
    If Opcao <> "C" Then TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    If TxtEmpresa = "" Then Exit Sub
    FocoPoint = False
    TxtEmpresa = ""
    TxtRegistro = ""
    TxtDataEntrada = ""
    TxtDataEscrituracao = ""
    TxtValorCredito = ""
    TxtValorCreditoST = ""
    TxtValorCreditoCT = ""
    TxtValorCreditoDA = ""
    TxtValorIcmsDifal = ""
    LblTotalCredito = ""
    TxtClassificacao = ""
    TxtParcela = ""
    TxtObservacao = ""
    LblRegistroDescricao.Caption = ""
    LblEmpresaDescricao.Caption = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtEmpresa.BackColor = &H80000005
    '********************************************* COMPONENTE *******************************************************************
    ScrollComponente = 0
    For A = 0 To 16
        TxtGridComponente(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE " + "T" + UsuarioCodigo + "_LivCiapComponenteTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivCiapComponente.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridLivCiapComponente.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridComponente.DataSource = TblGridLivCiapComponente
    '********************************************* ITEM *************************************************************************
    ScrollItem = 0
    For A = 0 To 3
        TxtGridItem(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE LivCiapCafItemTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivCiapCafItem.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridLivCiapCafItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridLivCiapCafItem
    '****************************************************************************************************************************
    '********************************************* MOV **************************************************************************
    ScrollMov = 0
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE LivCiapMovTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivCiapMov.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridLivCiapMov.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridMov.DataSource = TblGridLivCiapMov
End Sub
Private Sub Botao_Gravar()
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
        '************************************************************************************************************************
        'If TxtEmpresa  = "" Then TxtEmpresa.SetFocus : Exit Sub
        'If TxtRegistro  = "" Then TxtRegistro.SetFocus : Exit Sub
        'If TxtDataEntrada  = "" Then TxtDataEntrada.SetFocus : Exit Sub
        'If TxtDataEscrituracao  = "" Then TxtDataEscrituracao.SetFocus : Exit Sub
        'If TxtValorCredito  = "" Then TxtValorCredito.SetFocus : Exit Sub
        'If TxtValorCreditoSt= "" Then TxtValorCreditoSt.SetFocus : Exit Sub
        'If TxtValorCreditoCt= "" Then TxtValorCreditoCt.SetFocus : Exit Sub
        'If TxtValorCreditoDa= "" Then TxtValorCreditoDa.SetFocus : Exit Sub
        'If TxtValorIcmsDifal= "" Then TxtValorIcmsDifal.SetFocus : Exit Sub
        'If TxtClassificacao  = "" Then TxtClassificacao.SetFocus : Exit Sub
        'If TxtParcela  = "" Then TxtParcela.SetFocus : Exit Sub
        'If TxtObservacao  = "" Then TxtObservacao.SetFocus : Exit Sub
        '************************************************************************************************************************
        If Opcao <> "C" Then
            Gravar.Enabled = True
            Gravar.SetFocus
        End If
End Sub
Private Sub PosicionarGrid()
    '********************************************* COMPONENTE *******************************************************************
    PosL = 400
    ScrollComponente.Min = 0
    ScrollComponente.Value = 0
    ScrollComponente.Max = 0
    For A = 0 To 16
        TxtGridComponente(A).Alignment = DBGridComponente.Columns(A).Alignment
        TxtGridComponente(A).Top = 0
        TxtGridComponente(A).Left = PosL
        TxtGridComponente(A).Width = DBGridComponente.Columns(A).Width
        ScrollComponente.Max = ScrollComponente.Max + DBGridComponente.Columns(A).Width
        PosL = PosL + DBGridComponente.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraComponentePrincipal.Caption = ""
    FraComponente.Caption = ""
    FraComponenteBase.Caption = ""
    FraComponenteNavega.Caption = ""
    FraComponenteDados.Caption = ""
    FraComponenteBase.BorderStyle = 0
    FraComponenteNavega.BorderStyle = 0
    FraComponenteDados.BorderStyle = 0
    FraComponenteBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridComponente.Left = 100
    DBGridComponente.Top = 50
    DBGridComponente.Height = 1500
    DBGridComponente.Width = PosL
    '****************************************************************************************************************************
    FraComponente.Left = 100
    FraComponente.Top = 150
    FraComponente.Height = 2800
    FraComponente.Width = 10300
    '****************************************************************************************************************************
    FraComponenteBase.Left = 700
    FraComponenteBase.Top = 120
    FraComponenteBase.Height = 2100
    FraComponenteBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraComponenteNavega.Left = 0
    FraComponenteNavega.Top = 0
    FraComponenteNavega.Height = 1550
    FraComponenteNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraComponenteDados.Left = 0
    FraComponenteDados.Top = 1600
    FraComponenteDados.Height = 500
    FraComponenteDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraComponenteBotao.Left = 1000
    FraComponenteBotao.Top = 2300
    FraComponenteBotao.Height = 400
    FraComponenteBotao.Width = 1300
    '****************************************************************************************************************************
    CmdComponenteFirst.Left = 100
    CmdComponenteFirst.Top = 500
    CmdComponenteFirst.Height = 300
    CmdComponenteFirst.Width = 300
    '****************************************************************************************************************************
    CmdComponentePrevious.Left = 100
    CmdComponentePrevious.Top = 800
    CmdComponentePrevious.Height = 300
    CmdComponentePrevious.Width = 300
    '****************************************************************************************************************************
    CmdComponenteNext.Left = 100
    CmdComponenteNext.Top = 1100
    CmdComponenteNext.Height = 300
    CmdComponenteNext.Width = 300
    '****************************************************************************************************************************
    CmdComponenteLast.Left = 100
    CmdComponenteLast.Top = 1400
    CmdComponenteLast.Height = 300
    CmdComponenteLast.Width = 300
    '****************************************************************************************************************************
    CmdComponenteScroll.Left = 500
    '********************************************* ITEM *************************************************************************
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
    DBGridItem.Height = 1500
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
    FraItemNavega.Height = 1550
    FraItemNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraItemDados.Left = 0
    FraItemDados.Top = 1600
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
    '****************************************************************************************************************************
'******************* Mov ***********************************
    PosL = 400
    ScrollMov.Min = 0
    ScrollMov.Value = 0
    ScrollMov.Max = 0
    For A = 0 To 11
        ScrollMov.Max = ScrollMov.Max + DBGridMov.Columns(A).Width
        PosL = PosL + DBGridMov.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraMovPrincipal.Caption = ""
    FraMov.Caption = ""
    FraMovBase.Caption = ""
    FraMovNavega.Caption = ""
    FraMovBase.BorderStyle = 0
    FraMovNavega.BorderStyle = 0
    FraMovBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridMov.Left = 100
    DBGridMov.Top = 50
    DBGridMov.Height = 1500
    DBGridMov.Width = PosL
    '****************************************************************************************************************************
    FraMov.Left = 100
    FraMov.Top = 150
    FraMov.Height = 2800
    FraMov.Width = 10300
    '****************************************************************************************************************************
    FraMovBase.Left = 700
    FraMovBase.Top = 120
    FraMovBase.Height = 2100
    FraMovBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraMovNavega.Left = 0
    FraMovNavega.Top = 0
    FraMovNavega.Height = 1550
    FraMovNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraMovBotao.Left = 1000
    FraMovBotao.Top = 2300
    FraMovBotao.Height = 400
    FraMovBotao.Width = 1300
    '****************************************************************************************************************************
    CmdMovFirst.Left = 100
    CmdMovFirst.Top = 500
    CmdMovFirst.Height = 300
    CmdMovFirst.Width = 300
    '****************************************************************************************************************************
    CmdMovPrevious.Left = 100
    CmdMovPrevious.Top = 800
    CmdMovPrevious.Height = 300
    CmdMovPrevious.Width = 300
    '****************************************************************************************************************************
    CmdMovNext.Left = 100
    CmdMovNext.Top = 1100
    CmdMovNext.Height = 300
    CmdMovNext.Width = 300
    '****************************************************************************************************************************
    CmdMovLast.Left = 100
    CmdMovLast.Top = 1400
    CmdMovLast.Height = 300
    CmdMovLast.Width = 300
    '****************************************************************************************************************************
    CmdMovScroll.Left = 500
    '****************************************************************************************************************************
End Sub
Private Sub ScrollComponente_Change()
    '********************************************* COMPONENTE *******************************************************************
    FraComponenteNavega.Left = -ScrollComponente.Value
    FraComponenteDados.Left = -ScrollComponente.Value
End Sub
Private Sub ScrollItem_Change()
    '********************************************* ITEM *************************************************************************
    FraItemNavega.Left = -ScrollItem.Value
    FraItemDados.Left = -ScrollItem.Value
End Sub
Private Sub ScrollMov_Change()
    '********************************************* MOV **************************************************************************
    FraMovNavega.Left = -ScrollMov.Value
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraComponenteDados.Enabled = True
    Else
        FraComponenteDados.Enabled = False
    End If
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 1 Then
        If Opcao = "I" Or Opcao = "A" Then
            CmdComponente_Click (0)
        Else
            CmdComponente(0).SetFocus
        End If
    End If
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraItemDados.Enabled = True
    Else
        FraItemDados.Enabled = False
    End If
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 1 Then
        If Opcao = "I" Or Opcao = "A" Then
            CmdItem_Click (0)
        Else
            CmdItem(0).SetFocus
        End If
    End If
    If DiretoCaf = True And TabNavegacao.Tab = 2 Then
       TabNavegacao.Tab = 0
    End If
    If DiretoCaf = True And TabNavegacao.Tab = 3 Then
       TabNavegacao.Tab = 0
    End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    '****************************************************************************************************************************
    CmdOkEfetivar.Visible = False
    '****************************************************************************************************************************
    If Button.Key = "CmdIncluir" Then
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        '************************************************************************************************************************
        CmdOkEfetivar.Visible = True
        '************************************************************************************************************************
        DoEvents
        TxtRegistro.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        '************************************************************************************************************************
        CmdOkEfetivar.Visible = True
        '************************************************************************************************************************
        DoEvents
        TxtRegistro.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
        Exit Sub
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
        OptEmpresa.Visible = True
        OptRegistro.Visible = True
        Navega.Visible = True
        DoEvents
        OptEmpresa.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "LivCiapCaf.Rpt"
        Imprimir.WindowTitle = "Relatório de Cadastro de LivCiapCaf"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivCiapCaf.Show
    End If
    If Button.Key = "CmdCalcular" Then
        Me.Hide
        Msg = MsgBox("Deseja Importar e calcular agora a apropriação" + Chr(13) + "    desta Empresa em  " + Format(TblWorkEmp("Data"), "MM/YYYY") + " ???", vbQuestion + vbYesNo, "Atenção!")
        Me.Show: DoEvents
        If Msg = vbYes Then
            ImportarBens
            Opcao = "X"
            CalculoGeral
            On Error Resume Next
            Me.Visible = False
            FrmLivCiapMov.Show
            Me.Visible = True
            '********************************************************************************************************************
            AjustaParcelas
            '********************************************************************************************************************
            Exit Sub
        End If
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
        Exit Sub
    End If
    If Button.Key = "CmdSobre" Then
        HelpHtm = "F:\Integrado\Help\" + Mid(Me.Name, 4) + ".Htm"
        FrmHelpHtm.Show
        Exit Sub
    End If
End Sub
Private Sub ImportarBens()
    '-----------------------------------------------------------------------------------------------
    SQL = " SELECT * FROM CafBens " + Chr(13)
    SQL = SQL + " WHERE Ciap = 'X' " + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND (CiapEscrituracao " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "      OR" + Chr(13)
    SQL = SQL + "      DataBase " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "     )" + Chr(13)
    SQL = SQL + " AND (NVL(CreditoIcms,0) +  NVL(CreditoIcmsSt,0) +  NVL(CreditoIcmsCt,0) + NVL(CreditoIcmsDa,0) +  NVL(IcmsDifal,0)) > 0" + Chr(13)
    
    
   'SQL = SQL + " AND Registro = '0500003-00'" + Chr(13) ' QUICKACESS TESTE

    
    
    SQL = SQL + " ORDER BY Empresa,Registro"
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Set TblConsCafBens = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsCafBens.EOF) Then
        TblConsCafBens.MoveFirst
        While Not (TblConsCafBens.EOF)
            '-----------------------------------------------------------------------------------------------
            Termometro.Value = Termometro.Value + 1
            '-----------------------------------------------------------------------------------------------
            SQL = " SELECT Registro FROM LivCiapCaf" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsCafBens("Registro"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                SQL = " INSERT INTO LivCiapCaf (" + Chr(13)
                SQL = SQL + " Empresa ," + Chr(13)
                SQL = SQL + " Registro ," + Chr(13)
                SQL = SQL + " DataEntrada ," + Chr(13)
                SQL = SQL + " DataEscrituracao ," + Chr(13)
                SQL = SQL + " FornecedorNome ," + Chr(13)
                SQL = SQL + " NumDocEntrada ," + Chr(13)
                SQL = SQL + " Serie ," + Chr(13)
                SQL = SQL + " NumDocSaida ," + Chr(13)
                SQL = SQL + " ChaveNfe ," + Chr(13)
                SQL = SQL + " Observacao ," + Chr(13)
                SQL = SQL + " Parcela ," + Chr(13)
                SQL = SQL + " Produto ," + Chr(13)
                SQL = SQL + " TabelaFator ," + Chr(13)
                SQL = SQL + " ValorCredito ," + Chr(13)
                SQL = SQL + " ValorCreditoCt ," + Chr(13)
                SQL = SQL + " ValorCreditoDa ," + Chr(13)
                SQL = SQL + " ValorIcmsDifal ," + Chr(13)
                SQL = SQL + " ValorCreditoSt ," + Chr(13)
                SQL = SQL + " ValorCreditoOk ," + Chr(13)
                SQL = SQL + " Classificacao)" + Chr(13)
                SQL = SQL + " VALUES ("
                SQL = SQL + MSqlStr(TblConsCafBens("Empresa")) + "," + Chr(13)                                                                ' Empresa
                SQL = SQL + MSqlStr(TblConsCafBens("Registro")) + "," + Chr(13)                                                               ' Registro
                SQL = SQL + MSqlDat(TblConsCafBens("DataBase")) + "," + Chr(13)                                                               ' DataEntrada
                SQL = SQL + MSqlDat(TblConsCafBens("CiapEscrituracao")) + "," + Chr(13)                                                       ' DataEscrituracao
                SQL = SQL + MSqlStr(Left(MNull(TblConsCafBens("FornecedorNome")), 30)) + "," + Chr(13)                                        ' FornecedorNome
                SQL = SQL + MSqlStr(TblConsCafBens("Documento")) + "," + Chr(13)                                                              ' NumDocEntrada
                SQL = SQL + MSqlStr(TblConsCafBens("Serie")) + "," + Chr(13)                                                                  ' Serie
                SQL = SQL + MSqlStr(Mid(MNull(TblConsCafBens("BaixaChaveNfe")), 29, 6)) + "," + Chr(13)                                       ' NumDocSaida
                SQL = SQL + MSqlStr(MNull(TblConsCafBens("ChaveNfe"))) + "," + Chr(13)                                                        ' ChaveNfe
                SQL = SQL + MSqlStr(MNull(TblConsCafBens("Observacao"))) + "," + Chr(13)                                                      ' Observacao
                SQL = SQL + MSqlStr(TblConsCafBens("Parcela")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsCafBens("Produto")) + "," + Chr(13)                                                                ' Produto
                SQL = SQL + MSqlStr(TblConsCafBens("Parcela")) + "," + Chr(13)                                                                                    ' TabelaFator
                SQL = SQL + MSqlNum(TblConsCafBens("CreditoIcms")) + "," + Chr(13)                                                            ' ValorCredito
                SQL = SQL + MSqlNum(TblConsCafBens("CreditoIcmsCt")) + "," + Chr(13)                                                          ' ValorCreditoCt
                SQL = SQL + MSqlNum(TblConsCafBens("CreditoIcmsDa")) + "," + Chr(13)                                                          ' ValorCreditoDa
                SQL = SQL + MSqlNum(TblConsCafBens("IcmsDifal")) + "," + Chr(13)                                                              ' ValorIcmsDifal
                SQL = SQL + MSqlNum(TblConsCafBens("CreditoIcmsSt")) + "," + Chr(13)                                                          ' ValorCreditoSt
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                                        ' ValorCreditoOk
                SQL = SQL + MSqlStr(TblConsCafBens("Classificacao")) + ")"                                                                    ' Classificacao
                AbreTabela.SqlSELECT (SQL)
                '-----------------------------------------------------------------------------------------------
            Else
                SQL = " UPDATE LivCiapCaf SET" + Chr(13)
                SQL = SQL + " Empresa = " + MSqlStr(TblConsCafBens("Empresa")) + "," + Chr(13)
                SQL = SQL + " Registro = " + MSqlStr(TblConsCafBens("Registro")) + "," + Chr(13)
                SQL = SQL + " DataEntrada = " + MSqlDat(TblConsCafBens("DataBase")) + "," + Chr(13)
                SQL = SQL + " DataEscrituracao = " + MSqlDat(TblConsCafBens("CiapEscrituracao")) + "," + Chr(13)
                SQL = SQL + " FornecedorNome = " + MSqlStr(Left(MNull(TblConsCafBens("FornecedorNome")), 30)) + "," + Chr(13)
                SQL = SQL + " NumDocEntrada = " + MSqlStr(TblConsCafBens("Documento")) + "," + Chr(13)
                SQL = SQL + " Serie = " + MSqlStr(TblConsCafBens("Serie")) + "," + Chr(13)
                SQL = SQL + " NumDocSaida = " + MSqlStr(Mid(MNull(TblConsCafBens("BaixaChaveNfe")), 29, 6)) + "," + Chr(13)
                SQL = SQL + " ChaveNfe = " + MSqlStr(MNull(TblConsCafBens("ChaveNfe"))) + "," + Chr(13)
                SQL = SQL + " Observacao = " + MSqlStr(MNull(TblConsCafBens("Observacao"))) + "," + Chr(13)
                SQL = SQL + " Parcela = " + MSqlStr(TblConsCafBens("Parcela")) + "," + Chr(13)
                SQL = SQL + " Produto = " + MSqlStr(TblConsCafBens("Produto")) + "," + Chr(13)
                SQL = SQL + " TabelaFator = " + MSqlStr(TblConsCafBens("Parcela")) + "," + Chr(13)
                SQL = SQL + " ValorCredito = " + MSqlNum(TblConsCafBens("CreditoIcms")) + "," + Chr(13)
                SQL = SQL + " ValorCreditoCt = " + MSqlNum(TblConsCafBens("CreditoIcmsCt")) + "," + Chr(13)
                SQL = SQL + " ValorCreditoDa = " + MSqlNum(TblConsCafBens("CreditoIcmsDa")) + "," + Chr(13)
                SQL = SQL + " ValorIcmsDifal = " + MSqlNum(TblConsCafBens("IcmsDifal")) + "," + Chr(13)
                SQL = SQL + " ValorCreditoSt = " + MSqlNum(TblConsCafBens("CreditoIcmsSt")) + "," + Chr(13)
                SQL = SQL + " ValorCreditoOk = " + MSqlNum(0) + "," + Chr(13)
                SQL = SQL + " Classificacao = " + MSqlStr(TblConsCafBens("Classificacao")) + " " + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsCafBens("Registro"))
                AbreTabela.SqlSELECT (SQL)
            End If
            '---------------------------------------------------------------------------------------------------
            Set TblCons = Nothing
            SQL = " SELECT Registro FROM LivCiapComponente" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsCafBens("Registro"))
            Set TblConsComponente = AbreTabela.SqlSELECT(SQL)
            If TblConsComponente.EOF Then
                SQL = " INSERT INTO LivCiapComponente (" + Chr(13)
                SQL = SQL + " Registro" + ", " + Chr(13)
                SQL = SQL + " Sequencia" + ", " + Chr(13)
                SQL = SQL + " DataEntrada" + ", " + Chr(13)
                SQL = SQL + " Produto" + ", " + Chr(13)
                SQL = SQL + " Fornecedor" + ", " + Chr(13)
                SQL = SQL + " Documento" + ", " + Chr(13)
                SQL = SQL + " Modelo" + ", " + Chr(13)
                SQL = SQL + " Serie" + ", " + Chr(13)
                SQL = SQL + " ChaveNfe" + ", " + Chr(13)
                SQL = SQL + " ItemNf" + ", " + Chr(13)
                SQL = SQL + " ValorCredito" + ", " + Chr(13)
                SQL = SQL + " ValorCreditoSt" + ", " + Chr(13)
                SQL = SQL + " ValorCreditoCt" + ", " + Chr(13)
                SQL = SQL + " ValorCreditoDa" + ", " + Chr(13)
                SQL = SQL + " ValorIcmsDifal" + ", " + Chr(13)
                SQL = SQL + " Parcela" + ") " + Chr(13)
                SQL = SQL + " VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblConsCafBens("Registro")) + "," + Chr(13)                                                               ' Registro
                SQL = SQL + MSqlStr("0000000000") + ", " + Chr(13)                                                                            ' Sequencia
                SQL = SQL + MSqlDat(TblConsCafBens("CiapEscrituracao")) + "," + Chr(13)                                                       ' DataEntrada
                SQL = SQL + MSqlStr(TblConsCafBens("Produto")) + "," + Chr(13)                                                                ' Produto
                SQL = SQL + MSqlStr(TblConsCafBens("Fornecedor")) + "," + Chr(13)                                                             ' Fornecedor
                SQL = SQL + MSqlStr(TblConsCafBens("Documento")) + "," + Chr(13)                                                              ' NumDocEntrada
                SQL = SQL + MSqlStr(TblConsCafBens("Especie")) + "," + Chr(13)                                                                ' Modelo
                SQL = SQL + MSqlStr(TblConsCafBens("Serie")) + "," + Chr(13)                                                                  ' Serie
                SQL = SQL + MSqlStr(MNull(TblConsCafBens("ChaveNfe"))) + "," + Chr(13)                                                               ' ChaveNfe
                SQL = SQL + MSqlNum(TblConsCafBens("ItemNf")) + ", " + Chr(13)                                                                ' ItemNf
                SQL = SQL + MSqlNum(TblConsCafBens("CreditoIcms")) + "," + Chr(13)                                                            ' ValorCredito
                SQL = SQL + MSqlNum(TblConsCafBens("CreditoIcmsSt")) + "," + Chr(13)                                                          ' ValorCreditoSt
                SQL = SQL + MSqlNum(TblConsCafBens("CreditoIcmsCt")) + "," + Chr(13)                                                          ' ValorCreditoCt
                SQL = SQL + MSqlNum(TblConsCafBens("CreditoIcmsDa")) + "," + Chr(13)                                                          ' ValorCreditoDa
                SQL = SQL + MSqlNum(TblConsCafBens("IcmsDifal")) + "," + Chr(13)                                                              ' ValorIcmsDifal
                 
                'quickacessPAROU AQUI
                 
                SQL = SQL + MSqlNum(MVal(TxtParcela)) + ")"
                'SQL = SQL + MSqlNum(DateDiff("M", TblConsCafBens("CiapInicial"), TblConsCafBens("CiapFinal"))) + ")"                          ' Parcela
                AbreTabela.SqlSELECT (SQL)
                '-----------------------------------------------------------------------------------------------
            Else
                '-----------------------------------------------------------------------------------------------
                SQL = " UPDATE LivCiapComponente SET" + Chr(13)
                SQL = SQL + " Registro = " + MSqlStr(TblConsCafBens("Registro")) + "," + Chr(13)
                SQL = SQL + " Sequencia = " + MSqlStr("0000000000") + ", " + Chr(13)
                SQL = SQL + " DataEntrada = " + MSqlDat(TblConsCafBens("CiapEscrituracao")) + "," + Chr(13)
                SQL = SQL + " Produto = " + MSqlStr(TblConsCafBens("Produto")) + "," + Chr(13)
                SQL = SQL + " Fornecedor = " + MSqlStr(TblConsCafBens("Fornecedor")) + "," + Chr(13)
                SQL = SQL + " Documento = " + MSqlStr(TblConsCafBens("Documento")) + "," + Chr(13)
                SQL = SQL + " Modelo = " + MSqlStr(TblConsCafBens("Especie")) + "," + Chr(13)
                SQL = SQL + " Serie = " + MSqlStr(TblConsCafBens("Serie")) + "," + Chr(13)
                SQL = SQL + " ChaveNfe = " + MSqlStr(MNull(TblConsCafBens("ChaveNfe"))) + "," + Chr(13)
                SQL = SQL + " ItemNf = " + MSqlNum(TblConsCafBens("ItemNf")) + ", " + Chr(13)
                SQL = SQL + " ValorCredito = " + MSqlNum(TblConsCafBens("CreditoIcms")) + "," + Chr(13)
                SQL = SQL + " ValorCreditoSt = " + MSqlNum(TblConsCafBens("CreditoIcmsSt")) + "," + Chr(13)
                SQL = SQL + " ValorCreditoCt = " + MSqlNum(TblConsCafBens("CreditoIcmsCt")) + "," + Chr(13)
                SQL = SQL + " ValorCreditoDa = " + MSqlNum(TblConsCafBens("CreditoIcmsDa")) + "," + Chr(13)
                SQL = SQL + " ValorIcmsDifal = " + MSqlNum(TblConsCafBens("IcmsDifal")) + "," + Chr(13)
                SQL = SQL + " Parcela = " + MSqlNum(TblConsCafBens("Parcela")) + " " + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsCafBens("Registro"))
                SQL = SQL + " AND Sequencia = " + MSqlStr("0000000000")
                AbreTabela.SqlSELECT (SQL)
                '-----------------------------------------------------------------------------------------------
            End If
            '---------------------------------------------------------------------------------------------------
            Set TblConsComponente = Nothing
            TblConsCafBens.MoveNext
        Wend
    End If
    Set TblConsCafBens = Nothing
    '-----------------------------------------------------------------------------------------------
    '-----------------------------------------------------------------------------------------------
    '-----------------------------------------------------------------------------------------------
    '-----------------------------------------------------------------------------------------------
    SQL = " SELECT * FROM CafBens " + Chr(13)
    SQL = SQL + " WHERE Ciap = 'X' " + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND CiapEscrituracao " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND EmFormacao  = 'X' " + Chr(13)
    SQL = SQL + " AND NVL(CreditoIcms,0) +  NVL(CreditoIcmsSt,0) +  NVL(CreditoIcmsCt,0) +  NVL(CreditoIcmsDa,0) > 0" + Chr(13)
   'SQL = SQL + " AND Registro = '3200011-00'" + Chr(13)  '<<<---- TESTE
    SQL = SQL + " ORDER BY Empresa,Registro"
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Set TblConsCafBens = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsCafBens.EOF) Then
        TblConsCafBens.MoveFirst
        While Not (TblConsCafBens.EOF)
            '-----------------------------------------------------------------------------------------------
            Termometro.Value = Termometro.Value + 1: DoEvents
            '-----------------------------------------------------------------------------------------------

            '-----------------------------------------------------------------------------------------------
            TxtRegistro = TblConsCafBens("Registro")
            SQL = "SELECT * FROM LivCiapCaf WHERE Registro = " + MSqlStr(TxtRegistro) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
            Set TblLivCiapCaf = AbreTabela.SqlSELECT(SQL)
            Ler_Tabela
            '-----------------------------------------------------------------------------------------------
            SQL = " DELETE " + "T" + UsuarioCodigo + "_LivCiapComponenteTmp " + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
            SQL = SQL + " AND   Sequencia <> " + MSqlStr("0000000000")
            AbreTabela.SqlSELECT (SQL)
            '-----------------------------------------------------------------------------------------------
            SQL = " SELECT" + Chr(13)
            SQL = SQL + " Registro, " + Chr(13)
            SQL = SQL + " '00000'||Sequencia AS Sequencia, " + Chr(13)
            SQL = SQL + " Aquisicao, " + Chr(13)
            SQL = SQL + " Documento," + Chr(13)
            SQL = SQL + " Modelo," + Chr(13)
            SQL = SQL + " Serie," + Chr(13)
            SQL = SQL + " ItemNf," + Chr(13)
            SQL = SQL + " ChaveNfe," + Chr(13)
            SQL = SQL + " ValorAquisicao," + Chr(13)
            SQL = SQL + " CreditoIcms," + Chr(13)
            SQL = SQL + " CreditoIcmsSt," + Chr(13)
            SQL = SQL + " CreditoIcmsCt," + Chr(13)
            SQL = SQL + " CreditoIcmsDa," + Chr(13)
            SQL = SQL + " NVL(Fornecedor,'00000-0') AS Fornecedor," + Chr(13)
            SQL = SQL + " FornecedorNome," + Chr(13)
            SQL = SQL + " Descricao," + Chr(13)
            SQL = SQL + " Empresa," + Chr(13)
            SQL = SQL + " NVL(Produto,'00000-0') AS Produto," + Chr(13)
            SQL = SQL + " ParcelasCiap " + Chr(13)
            SQL = SQL + " FROM CafBensFormacao" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
            SQL = SQL + " ORDER BY Sequencia"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                '****************************************************************************************************************
                While Not (TblCons.EOF)
                    SQL = " SELECT" + Chr(13)
                    SQL = SQL + " Registro" + Chr(13)
                    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_LivCiapComponenteTmp" + Chr(13)
                    SQL = SQL + " WHERE Sequencia = " + MSqlStr(TblCons("Sequencia"))
                    SQL = SQL + " AND Registro = " + MSqlStr(TblCons("Registro"))
                    Set TblConsoK = AbreTabela.SqlSELECT(SQL)
                    If Not IsNull(TblConsoK(0)) Then
                        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivCiapComponenteTmp (" + Chr(13)
                        SQL = SQL + "Registro" + ", " + Chr(13)
                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                        SQL = SQL + "DataEntrada" + ", " + Chr(13)
                        SQL = SQL + "Produto" + ", " + Chr(13)
                        SQL = SQL + "Fornecedor" + ", " + Chr(13)
                        SQL = SQL + "Documento" + ", " + Chr(13)
                        SQL = SQL + "Modelo" + ", " + Chr(13)
                        SQL = SQL + "Serie" + ", " + Chr(13)
                        SQL = SQL + "ChaveNfe" + ", " + Chr(13)
                        SQL = SQL + "ItemNf" + ", " + Chr(13)
                        SQL = SQL + "ValorCredito" + ", " + Chr(13)
                        SQL = SQL + "ValorCreditoSt" + ", " + Chr(13)
                        SQL = SQL + "ValorCreditoCt" + ", " + Chr(13)
                        SQL = SQL + "ValorCreditoDa" + ", " + Chr(13)
                        SQL = SQL + "ValorIcmsDifal" + ", " + Chr(13)
                        SQL = SQL + "Parcela" + ") " + Chr(13)
                        SQL = SQL + "VALUES ( " + Chr(13)
                        SQL = SQL + MSqlStr(TxtRegistro.Text) + ", " + Chr(13)            'Registro
                        SQL = SQL + MSqlStr(TblCons("Sequencia")) + ", " + Chr(13)        'Sequencia
                        SQL = SQL + MSqlDat(TblCons("Aquisicao")) + ", " + Chr(13)        'DataEntrada
                        SQL = SQL + MSqlStr(TblCons("Produto")) + ", " + Chr(13)          'Produto
                        SQL = SQL + MSqlStr(TblCons("Fornecedor")) + ", " + Chr(13)       'Fornecedor
                        SQL = SQL + MSqlStr(TblCons("Documento")) + ", " + Chr(13)        'Documento
                        SQL = SQL + MSqlStr(TblCons("Modelo")) + ", " + Chr(13)           'Modelo
                        SQL = SQL + MSqlStr(TblCons("Serie")) + ", " + Chr(13)            'Serie
                        SQL = SQL + MSqlStr(MNull(TblCons("ChaveNfe"))) + ", " + Chr(13)         'ChaveNfe
                        SQL = SQL + MSqlNum(TblCons("ItemNf")) + ", " + Chr(13)           'ItemNf
                        SQL = SQL + MSqlNum(TblCons("CreditoIcms")) + ", " + Chr(13)      'ValorCredito
                        SQL = SQL + MSqlNum(TblCons("CreditoIcmsSt")) + ", " + Chr(13)    'ValorCreditoSt
                        SQL = SQL + MSqlNum(TblCons("CreditoIcmsCt")) + ", " + Chr(13)    'ValorCreditoCt
                        SQL = SQL + MSqlNum(TblCons("CreditoIcmsDa")) + ", " + Chr(13)    'ValorCreditoDa
                        SQL = SQL + MSqlNum(TblCons("IcmsDifal")) + ", " + Chr(13)        'ValorIcmsDifal
                        SQL = SQL + MSqlNum(TblCons("ParcelasCiap")) + ") " + Chr(13)     'Parcela
                        AbreTabela.SqlSELECT (SQL)
                    Else
                        SQL = " UPDATE " + "T" + UsuarioCodigo + "_LivCiapComponenteTmp SET(" + Chr(13)
                        SQL = SQL + " DataEntrada = " + MSqlDat(TblCons("Aquisicao")) + ", " + Chr(13)        'DataEntrada
                        SQL = SQL + " Produto = " + MSqlStr(TblCons("Produto")) + ", " + Chr(13)              'Produto
                        SQL = SQL + " Fornecedor = " + MSqlStr(TblCons("Fornecedor")) + ", " + Chr(13)        'Fornecedor
                        SQL = SQL + " Documento = " + MSqlStr(TblCons("Documento")) + ", " + Chr(13)          'Documento
                        SQL = SQL + " Modelo = " + MSqlStr(TblCons("Modelo")) + ", " + Chr(13)                'Modelo
                        SQL = SQL + " Serie = " + MSqlStr(TblCons("Serie")) + ", " + Chr(13)                  'Serie
                        SQL = SQL + " ChaveNfe = " + MSqlStr(MNull(TblCons("ChaveNfe"))) + ", " + Chr(13)            'ChaveNfe
                        SQL = SQL + " ItemNf =" + MSqlNum(TblCons("ItemNf")) + ", " + Chr(13)                 'ItemNf
                        SQL = SQL + " ValorCredito =" + MSqlNum(TblCons("CreditoIcms")) + ", " + Chr(13)      'ValorCredito
                        SQL = SQL + " ValorCreditoSt =" + MSqlNum(TblCons("CreditoIcmsSt")) + ", " + Chr(13)  'ValorCreditoSt
                        SQL = SQL + " ValorCreditoCt =" + MSqlNum(TblCons("CreditoIcmsCt")) + ", " + Chr(13)  'ValorCreditoCt
                        SQL = SQL + " ValorCreditoDa =" + MSqlNum(TblCons("CreditoIcmsDa")) + ", " + Chr(13)  'ValorCreditoDa
                        SQL = SQL + " ValorIcmsDifal =" + MSqlNum(TblCons("IcmsDifal")) + ", " + Chr(13)      'ValorIcmsDifal
                        SQL = SQL + " Parcela =" + MSqlNum(TblCons("ParcelasCiap")) + "  " + Chr(13)          'Parcela
                        SQL = SQL + " WHERE Sequencia = " + MSqlStr(TblCons("Sequencia"))
                        SQL = SQL + " AND Registro = " + MSqlStr(TblCons("Registro"))
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    Set TblConsoK = Nothing
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '-----------------------------------------------------------------------------------------------
            Gravar_Tabela
            '-----------------------------------------------------------------------------------------------
    
            '-----------------------------------------------------------------------------------------------
            TblConsCafBens.MoveNext
        Wend
    End If
    Set TblConsCafBens = Nothing
    Limpa_Campos
    
    Termometro.Visible = False
End Sub

Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Empresa <> TxtEmpresa Then
            SQL = "SELECT Empresa FROM CadLivCiapCaf WHERE Empresa = " + MSqlStr(TxtEmpresa)
            Set TblLivCiapCaf = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivCiapCaf.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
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
    Exit Sub
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        '************************************************************************************************************************
        AjustaParcelas
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If Opcao = "I" And DiretoCaf = True Then Unload Me: Exit Sub
    '****************************************************************************************************************************
    Limpa_Campos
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
    TblLivCiapCaf.MoveFirst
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
    If TblLivCiapCaf.BOF Then Exit Sub
    TblLivCiapCaf.MovePrevious
    If TblLivCiapCaf.BOF Then Exit Sub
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
    If TblLivCiapCaf.EOF Then Exit Sub
    TblLivCiapCaf.MoveNext
    If TblLivCiapCaf.EOF Then Exit Sub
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
    TblLivCiapCaf.MoveLast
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
    Navega.SelStart = TblLivCiapCaf.AbsolutePosition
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
    TblLivCiapCaf.MoveFirst
    TblLivCiapCaf.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptEmpresa_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivCiapCaf"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivCiapCaf"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblLivCiapCaf = AbreTabela.SqlSELECT(SQL)
    TblLivCiapCaf.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptEmpresa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivCiapCaf"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivCiapCaf"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Registro"
    Set TblLivCiapCaf = AbreTabela.SqlSELECT(SQL)
    TblLivCiapCaf.MoveFirst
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
Private Sub TxtEmpresa_GotFocus()
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa")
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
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
        DispLblNavegacao
    End If
End Sub
Private Sub DescricaoEmpresa()
    If TxtEmpresa = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblEmpresaDescricao.Caption = TblCons("Nome")
    Else
        LblEmpresaDescricao.Caption = ""
        If TxtEmpresa <> "" Then
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtEmpresa = ""
            TxtEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtRegistro_GotFocus()
    MensStatusBar "[F1]-Grid   [F5]-Patrimonio"
    TxtRegistro.SelStart = 0
    TxtRegistro.SelLength = Len(TxtRegistro)
    TxtRegistro.BackColor = &H80000016
End Sub
Private Sub TxtRegistro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF5 Or KeyCode = vbKeyF9 Then
        TxtRegistro = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistro
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            FrmGridLivCiapCaf.Show
        End If
        If KeyCode = vbKeyF5 Then
            FrmGridCafBens.Show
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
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
    MascTip = "#######-##": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    DescricaoRegistro
    DispLblNavegacao
    SQL = "SELECT Registro,Empresa FROM LivCiapCaf WHERE Registro = " + MSqlStr(TxtRegistro) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblLivCiapCaf = AbreTabela.SqlSELECT(SQL)
    If Opcao = "I" Then CriarTabelaTmp
    If Not (TblLivCiapCaf.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Registro Já Cadastrado", vbExclamation, "Atenção !!!"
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
            MsgBox "Registro Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtRegistro.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub DescricaoRegistro()
    If TxtRegistro = "" Then Exit Sub
    SQL = "SELECT * FROM CafBens WHERE Registro = " + MSqlStr(TxtRegistro) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblRegistroDescricao.Caption = TblCons("Descricao")
        If MNull(TxtFornecedor) = "" Then TxtFornecedor = TblCons("Fornecedor")
        If MNull(TxtFornecedorNome) = "" Then TxtFornecedorNome = TblCons("FornecedorNome")
        TxtDataEntrada = TblCons("DataBase")
        TxtDataEscrituracao = MNull(TblCons("CiapEscrituracao"))
        TxtDocumento = TblCons("Documento")
        If MNull(TblCons("Ciap")) = "" Then
            Me.Hide
            MsgBox "Não Marcado como CIAP no CAF/Patrimonio", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            TxtRegistro.SetFocus
            GoTo 1000
        End If
        If TblCons("Fornecedor") = "00000-0" Then GoTo 1000
        SQL = "SELECT Nome FROM CadFornecedor WHERE Codigo = " + MSqlStr(TblCons("Fornecedor"))
        Set TblConsFor = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsFor.EOF) Then
            TxtFornecedorNome = TblConsFor("Nome")
        Else
            TxtFornecedorNome = TblCons("FornecedorNome")
        End If
        Set TblConsFor = Nothing
    Else
        LblRegistroDescricao.Caption = ""
        If TxtRegistro <> "" Then
            If Opcao = "X" Then Exit Sub
            MsgBox "Registro Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtRegistro = ""
            TxtRegistro.SetFocus
        End If
    End If
1000
    Set TblCons = Nothing
End Sub
Private Sub TxtDataEntrada_GotFocus()
    If TxtEmpresa <> "" And (TxtDataEntrada = "" Or Val(TxtDataEntrada) = 0) Then
        TxtDataEntrada = CStr(TblWorkEmp("Data"))
    End If
    TxtDataEntrada.SelStart = 0
    TxtDataEntrada.SelLength = Len(TxtDataEntrada)
    TxtDataEntrada.BackColor = &H80000016
End Sub
Private Sub TxtDataEntrada_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataEntrada_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataEntrada_LostFocus()
    TxtDataEntrada.BackColor = &H80000005
    If Len(TxtDataEntrada) <> 0 Then
        Set Foco = Me.TxtDataEntrada
        TxtDataEntrada = PFormat(TxtDataEntrada, "##/##/####")
    End If
End Sub
Private Sub TxtDataEscrituracao_GotFocus()
    If TxtEmpresa <> "" And (TxtDataEscrituracao = "" Or Val(TxtDataEscrituracao) = 0) Then
        TxtDataEscrituracao = TxtDataEntrada
    End If
    TxtDataEscrituracao.SelStart = 0
    TxtDataEscrituracao.SelLength = Len(TxtDataEscrituracao)
    TxtDataEscrituracao.BackColor = &H80000016
End Sub
Private Sub TxtDataEscrituracao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataEscrituracao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataEscrituracao_LostFocus()
    TxtDataEscrituracao.BackColor = &H80000005
    If Len(TxtDataEscrituracao) <> 0 Then
        Set Foco = Me.TxtDataEscrituracao
        TxtDataEscrituracao = PFormat(TxtDataEscrituracao, "##/##/####")
    End If
End Sub
Private Sub TxtValorCredito_GotFocus()
    TxtValorCredito.SelStart = 0
    TxtValorCredito.SelLength = Len(TxtValorCredito)
    TxtValorCredito.BackColor = &H80000016
End Sub
Private Sub TxtValorCredito_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorCredito_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorCredito_LostFocus()
    TxtValorCredito.BackColor = &H80000005
    If Len(TxtValorCredito) <> 0 Then
        TxtValorCredito = MFormat(TxtValorCredito, "999999999999#,##")
        CalcularCredito
    End If
End Sub
Private Sub TxtValorCreditoSt_GotFocus()
    TxtValorCreditoST.SelStart = 0
    TxtValorCreditoST.SelLength = Len(TxtValorCreditoST)
    TxtValorCreditoST.BackColor = &H80000016
End Sub
Private Sub TxtValorCreditoSt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorCreditoSt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorCreditoSt_LostFocus()
    TxtValorCreditoST.BackColor = &H80000005
    If Len(TxtValorCreditoST) <> 0 Then
        TxtValorCreditoST = MFormat(TxtValorCreditoST, "999999999999#,##")
        CalcularCredito
    End If
End Sub
Private Sub TxtValorCreditoCt_GotFocus()
    TxtValorCreditoCT.SelStart = 0
    TxtValorCreditoCT.SelLength = Len(TxtValorCreditoCT)
    TxtValorCreditoCT.BackColor = &H80000016
End Sub
Private Sub TxtValorCreditoCt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorCreditoCt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorCreditoCt_LostFocus()
    TxtValorCreditoCT.BackColor = &H80000005
    If Len(TxtValorCreditoCT) <> 0 Then
        TxtValorCreditoCT = MFormat(TxtValorCreditoCT, "999999999999#,##")
        CalcularCredito
    End If
End Sub
Private Sub TxtValorCreditoDa_GotFocus()
    TxtValorCreditoDA.SelStart = 0
    TxtValorCreditoDA.SelLength = Len(TxtValorCreditoDA)
    TxtValorCreditoDA.BackColor = &H80000016
End Sub
Private Sub TxtValorCreditoDa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorCreditoDa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorCreditoDa_LostFocus()
    TxtValorCreditoDA.BackColor = &H80000005
    If Len(TxtValorCreditoDA) <> 0 Then
        TxtValorCreditoDA = MFormat(TxtValorCreditoDA, "999999999999#,##")
        CalcularCredito
    End If
End Sub
Private Sub TxtValorIcmsDifal_GotFocus()
    TxtValorIcmsDifal.SelStart = 0
    TxtValorIcmsDifal.SelLength = Len(TxtValorIcmsDifal)
    TxtValorIcmsDifal.BackColor = &H80000016
End Sub
Private Sub TxtValorIcmsDifal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorIcmsDifal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorIcmsDifal_LostFocus()
    TxtValorIcmsDifal.BackColor = &H80000005
    If Len(TxtValorIcmsDifal) <> 0 Then
        TxtValorIcmsDifal = MFormat(TxtValorIcmsDifal, "999999999999#,##")
        CalcularCredito
    End If
End Sub
Private Sub CalcularCredito()
    LblTotalCredito = MFormat(MVal(TxtValorCredito) + MVal(TxtValorCreditoST) + MVal(TxtValorCreditoCT) + MVal(TxtValorCreditoDA) + MVal(TxtValorIcmsDifal), "999999999999#,##")
   'aqui-incluiu o difal
   'LblTotalCredito = MFormat(MVal(TxtValorCredito) + MVal(TxtValorCreditoST) + MVal(TxtValorCreditoCT) + MVal(TxtValorCreditoDA), "999999999999#,##")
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
        Transfer = UCase("Classificacao")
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtClassificacao_LostFocus()
    TxtClassificacao.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtClassificacao) <> 0 Then
        DescricaoClassificacao
    End If
End Sub
Private Sub DescricaoClassificacao()
    If TxtClassificacao = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM ContPlano WHERE Classificacao = " + MSqlStr(TxtClassificacao) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND Elementar = 'E'"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        MsgBox TblCons("Descricao"), , ""
    Else
        LblClassificacaoDescricao.Caption = ""
        If TxtClassificacao <> "" Then
            MsgBox "Classificacao Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtClassificacao = ""
            TxtClassificacao.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtParcela_GotFocus()
    TxtParcela.SelStart = 0
    TxtParcela.SelLength = Len(TxtParcela)
    TxtParcela.BackColor = &H80000016
End Sub
Private Sub TxtParcela_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtParcela_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtParcela_LostFocus()
    TxtParcela.BackColor = &H80000005
    If Len(TxtParcela) <> 0 Then
        TxtParcela = MFormat(TxtParcela, "99#")
        If Not (MVal(TxtParcela) = 24 Or MVal(TxtParcela) = 48) Then
           TxtParcela.SetFocus
        End If
    End If
End Sub
Private Sub TxtObservacao_GotFocus()
    TxtObservacao.SelStart = 0
    TxtObservacao.SelLength = Len(TxtObservacao)
    TxtObservacao.BackColor = &H80000016
End Sub
Private Sub TxtObservacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtObservacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        TabNavegacao.Tab = TabNavegacao.Tab + 1
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtObservacao_LostFocus()
    TxtObservacao.BackColor = &H80000005
End Sub
'********************************************************************************************************************************
'************************************************* COMPONENTE *******************************************************************
'********************************************************************************************************************************
Private Sub CmdComponente_GotFocus(Index As Integer)
    ScrollComponente.Value = 0
    FraComponenteNavega.Left = 0
End Sub
Private Sub CmdComponente_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdComponente_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdComponente(Index).SetFocus
End Sub
Private Sub CmdComponente_Click(Index As Integer)
    If TxtRegistro = "" Then Exit Sub
    If ColunaComponenteSel = "" Then ColunaComponenteSel = "Sequencia"
    If Index = 0 Then
        SQL = " SELECT SUM(ValorCredito),Sum(ValorCreditoST),SUM(ValorCreditoCT),Sum(ValorCreditoDA),Sum(ValorIcmsDifal)" + Chr(13)
        SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_LivCiapComponenteTmp" + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
        SQL = SQL + " AND   Sequencia <> '0000000000'"
        Set TblConsulta = AbreTabela.SqlSELECT(SQL)
        TxtValorCredito = PFormat(TblConsulta(0), "9999999#,##")
        TxtValorCreditoST = PFormat(TblConsulta(1), "9999999#,##")
        TxtValorCreditoCT = PFormat(TblConsulta(2), "9999999#,##")
        TxtValorCreditoDA = PFormat(TblConsulta(3), "9999999#,##")
        TxtValorIcmsDifal = PFormat(TblConsulta(4), "9999999#,##")
        CalcularCredito
    End If
    If Index = 3 Then
        Msg = MsgBox("Deseja importar como componentes todos os materiais em formação do patrimônio ???", vbQuestion + vbYesNo, "Atenção !!!")
        If Msg = vbYes Then
            Screen.MousePointer = vbHourglass
            SQL = " DELETE " + "T" + UsuarioCodigo + "_LivCiapComponenteTmp " + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
            SQL = SQL + " AND   Sequencia <> " + MSqlStr("0000000000")
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " SELECT" + Chr(13)
            SQL = SQL + " Registro, " + Chr(13)
            SQL = SQL + " '00000'||Sequencia AS Sequencia, " + Chr(13)
            SQL = SQL + " Aquisicao, " + Chr(13)
            SQL = SQL + " Documento," + Chr(13)
            SQL = SQL + " Modelo," + Chr(13)
            SQL = SQL + " Serie," + Chr(13)
            SQL = SQL + " ChaveNfe," + Chr(13)
            SQL = SQL + " CreditoIcms" + ", " + Chr(13)
            SQL = SQL + " CreditoIcmsSt" + ", " + Chr(13)
            SQL = SQL + " CreditoIcmsCt" + ", " + Chr(13)
            SQL = SQL + " CreditoIcmsDa" + ", " + Chr(13)
            SQL = SQL + " NVL(Fornecedor,'00000-0') AS Fornecedor," + Chr(13)
            SQL = SQL + " FornecedorNome," + Chr(13)
            SQL = SQL + " Descricao," + Chr(13)
            SQL = SQL + " Empresa," + Chr(13)
            SQL = SQL + " NVL(Produto,'00000-0') AS Produto," + Chr(13)
            SQL = SQL + " ParcelasCiap " + Chr(13)
            SQL = SQL + " FROM CafBensFormacao" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
            SQL = SQL + " ORDER BY Sequencia"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                '****************************************************************************************************************
                While Not (TblCons.EOF)
                    SQL = " SELECT" + Chr(13)
                    SQL = SQL + " Registro" + Chr(13)
                    SQL = SQL + " FROM LivCiapComponente" + Chr(13)
                    SQL = SQL + " WHERE Sequencia = " + MSqlStr(TblCons("Sequencia"))
                    SQL = SQL + " AND Registro = " + MSqlStr(TblCons("Registro"))
                    Set TblConsoK = AbreTabela.SqlSELECT(SQL)
                    If Not IsNull(TblConsoK(0)) Then
                        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivCiapComponenteTmp (" + Chr(13)
                        SQL = SQL + " Registro" + ", " + Chr(13)
                        SQL = SQL + " Sequencia" + ", " + Chr(13)
                        SQL = SQL + " DataEntrada" + ", " + Chr(13)
                        SQL = SQL + " Produto" + ", " + Chr(13)
                        SQL = SQL + " Fornecedor" + ", " + Chr(13)
                        SQL = SQL + " Documento" + ", " + Chr(13)
                        SQL = SQL + " Modelo" + ", " + Chr(13)
                        SQL = SQL + " Serie" + ", " + Chr(13)
                        SQL = SQL + " ChaveNfe" + ", " + Chr(13)
                        SQL = SQL + " ItemNf" + ", " + Chr(13)
                        SQL = SQL + " ValorCredito" + ", " + Chr(13)
                        SQL = SQL + " ValorCreditoSt" + ", " + Chr(13)
                        SQL = SQL + " ValorCreditoCt" + ", " + Chr(13)
                        SQL = SQL + " ValorCreditoDa" + ", " + Chr(13)
                        SQL = SQL + " ValorIcmsDifal" + ", " + Chr(13)
                        SQL = SQL + " Parcela" + ") " + Chr(13)
                        SQL = SQL + " VALUES ( " + Chr(13)
                        SQL = SQL + MSqlStr(TxtRegistro.Text) + ", " + Chr(13)            'Registro
                        SQL = SQL + MSqlStr(TblCons("Sequencia")) + ", " + Chr(13)        'Sequencia
                        SQL = SQL + MSqlDat(TblCons("Aquisicao")) + ", " + Chr(13)        'DataEntrada
                        SQL = SQL + MSqlStr(TblCons("Produto")) + ", " + Chr(13)          'Produto
                        SQL = SQL + MSqlStr(TblCons("Fornecedor")) + ", " + Chr(13)       'Fornecedor
                        SQL = SQL + MSqlStr(TblCons("Documento")) + ", " + Chr(13)        'Documento
                        SQL = SQL + MSqlStr(TblCons("Modelo")) + ", " + Chr(13)           'Modelo
                        SQL = SQL + MSqlStr(TblCons("Serie")) + ", " + Chr(13)            'Serie
                        SQL = SQL + MSqlStr(TblCons("ChaveNfe")) + ", " + Chr(13)         'ChaveNfe
                        SQL = SQL + MSqlNum(1) + ", " + Chr(13)                           'ItemNf
                        SQL = SQL + MSqlNum(TblCons("CreditoIcms")) + ", " + Chr(13)      'ValorCredito
                        SQL = SQL + MSqlNum(TblCons("CreditoIcmsSt")) + ", " + Chr(13)    'ValorCreditoSt
                        SQL = SQL + MSqlNum(TblCons("CreditoIcmsCt")) + ", " + Chr(13)    'ValorCreditoCt
                        SQL = SQL + MSqlNum(TblCons("CreditoIcmsDa")) + ", " + Chr(13)    'ValorCreditoDa
                        SQL = SQL + MSqlNum(TblCons("IcmsDifal")) + ", " + Chr(13)        'ValorIcmsDifal
                        SQL = SQL + MSqlNum(TblCons("ParcelasCiap")) + ") " + Chr(13)     'Parcela
                        AbreTabela.SqlSELECT (SQL)
                    Else
                        SQL = " UPDATE " + "T" + UsuarioCodigo + "_LivCiapComponenteTmp SET(" + Chr(13)
                        SQL = SQL + " DataEntrada = " + MSqlDat(TblCons("Aquisicao")) + ", " + Chr(13)        'DataEntrada
                        SQL = SQL + " Produto = " + MSqlStr(TblCons("Produto")) + ", " + Chr(13)              'Produto
                        SQL = SQL + " Fornecedor = " + MSqlStr(TblCons("Fornecedor")) + ", " + Chr(13)        'Fornecedor
                        SQL = SQL + " Documento = " + MSqlStr(TblCons("Documento")) + ", " + Chr(13)          'Documento
                        SQL = SQL + " Modelo = " + MSqlStr(TblCons("Modelo")) + ", " + Chr(13)                'Modelo
                        SQL = SQL + " Serie = " + MSqlStr(TblCons("Serie")) + ", " + Chr(13)                  'Serie
                        SQL = SQL + " ChaveNfe = " + MSqlStr(TblCons("ChaveNfe")) + ", " + Chr(13)            'ChaveNfe
                        SQL = SQL + " ItemNf =" + MSqlNum(1) + ", " + Chr(13)                                 'ItemNf
                        SQL = SQL + " ValorCredito =" + MSqlNum(TblCons("CreditoIcms")) + ", " + Chr(13)      'ValorCredito
                        SQL = SQL + " ValorCreditoSt =" + MSqlNum(TblCons("CreditoIcmsSt")) + ", " + Chr(13)  'ValorCreditoSt
                        SQL = SQL + " ValorCreditoCt =" + MSqlNum(TblCons("CreditoIcmsCt")) + ", " + Chr(13)  'ValorCreditoCt
                        SQL = SQL + " ValorCreditoDa =" + MSqlNum(TblCons("CreditoIcmsDa")) + ", " + Chr(13)  'ValorCreditoDa
                        SQL = SQL + " ValorIcmsDifal =" + MSqlNum(TblCons("IcmsDifal")) + ", " + Chr(13)      'ValorIcmsDifal
                        SQL = SQL + " Parcela =" + MSqlNum(TblCons("ParcelasCiap")) + "  " + Chr(13)          'Parcela
                        SQL = SQL + " WHERE Sequencia = " + MSqlStr(TblCons("Sequencia"))
                        SQL = SQL + " AND Registro = " + MSqlStr(TblCons("Registro"))
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    Set TblConsoK = Nothing
                    TblCons.MoveNext
                Wend
            End If
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        DisplayComponente
        '************************************************************************************************************************
        For A = 0 To 16
            TxtGridComponente(A) = ""
        Next A
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " LivCiapComponenteTmp.Sequencia As " + DBGridComponente.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapComponenteTmp.DataEntrada As " + DBGridComponente.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapComponenteTmp.Produto As " + DBGridComponente.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " CadProduto.NomeComplementar As " + DBGridComponente.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapComponenteTmp.Fornecedor As " + DBGridComponente.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " CadFornecedor.Nome As " + DBGridComponente.Columns(5).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapComponenteTmp.Documento As " + DBGridComponente.Columns(6).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapComponenteTmp.Modelo As " + DBGridComponente.Columns(7).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapComponenteTmp.Serie As " + DBGridComponente.Columns(8).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapComponenteTmp.ChaveNfe As " + DBGridComponente.Columns(9).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapComponenteTmp.ItemNf As " + DBGridComponente.Columns(10).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapComponenteTmp.ValorCredito As " + DBGridComponente.Columns(11).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapComponenteTmp.ValorCreditoSt As " + DBGridComponente.Columns(12).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapComponenteTmp.ValorCreditoCt As " + DBGridComponente.Columns(13).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapComponenteTmp.ValorCreditoDa As " + DBGridComponente.Columns(14).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapComponenteTmp.ValorIcmsDifal As " + DBGridComponente.Columns(15).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapComponenteTmp.Parcela As " + DBGridComponente.Columns(16).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivCiapComponenteTmp LivCiapComponenteTmp" + " ," + Chr(13)
        SQL = SQL + " CadProduto " + " ," + Chr(13)
        SQL = SQL + " CadFornecedor "
        SQL = SQL + " WHERE LivCiapComponenteTmp.Produto = CadProduto.Codigo " + Chr(13)
        SQL = SQL + " AND LivCiapComponenteTmp.Fornecedor = CadFornecedor.Codigo " + Chr(13)
        SQL = SQL + " AND LivCiapComponenteTmp.Registro = " + MSqlStr(TxtRegistro) + Chr(13)
        SQL = SQL + " ORDER BY LivCiapComponenteTmp.Sequencia"
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaComponenteSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaComponenteSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",LivCiapComponenteTmp.Sequencia"
        Else
            SQL = SQL + " ORDER BY LivCiapComponenteTmp.Sequencia"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridLivCiapComponente.Close
        On Error GoTo 0
        TblGridLivCiapComponente.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridComponente.DataSource = TblGridLivCiapComponente
        If Not (TblGridLivCiapComponente.EOF) Then TblGridLivCiapComponente.MoveFirst
        '************************************************************************************************************************
        CmdComponenteDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridComponente(0) = "" Then
        TxtGridComponente(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para AS Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    '****************************************************************************************************************************
    'CAMPOOBRIGATORIO
    '****************************************************************************************************************************
    If TxtGridComponente(0).Text = "" Then TxtGridComponente(0).SetFocus: Exit Sub
    If TxtGridComponente(1).Text = "" Then TxtGridComponente(1).SetFocus: Exit Sub
    If TxtGridComponente(2).Text = "" Then TxtGridComponente(2).SetFocus: Exit Sub
    If TxtGridComponente(3).Text = "" Then TxtGridComponente(3).SetFocus: Exit Sub
    If TxtGridComponente(4).Text = "" Then TxtGridComponente(4).SetFocus: Exit Sub
    If TxtGridComponente(5).Text = "" Then TxtGridComponente(5).SetFocus: Exit Sub
    If TxtGridComponente(6).Text = "" Then TxtGridComponente(6).SetFocus: Exit Sub
    If TxtGridComponente(7).Text = "" Then TxtGridComponente(7).SetFocus: Exit Sub
    If TxtGridComponente(8).Text = "" Then TxtGridComponente(8).SetFocus: Exit Sub
   'If TxtGridComponente(9).Text = "" Then TxtGridComponente(9).SetFocus: Exit Sub
    If TxtGridComponente(10).Text = "" Then TxtGridComponente(10).SetFocus: Exit Sub
    If TxtGridComponente(11).Text = "" Then TxtGridComponente(11).SetFocus: Exit Sub
    If TxtGridComponente(12).Text = "" Then TxtGridComponente(12).SetFocus: Exit Sub
    If TxtGridComponente(13).Text = "" Then TxtGridComponente(13).SetFocus: Exit Sub
    If TxtGridComponente(14).Text = "" Then TxtGridComponente(14).SetFocus: Exit Sub
    If TxtGridComponente(15).Text = "" Then TxtGridComponente(15).SetFocus: Exit Sub
    If TxtGridComponente(16).Text = "" Then TxtGridComponente(16).SetFocus: Exit Sub
    '********************************************* GRAVAR ***********************************************************************
    SQL = "DELETE " + "T" + UsuarioCodigo + "_LivCiapComponenteTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Sequencia = " + MSqlStr(TxtGridComponente(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivCiapComponenteTmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "DataEntrada" + ", " + Chr(13)
        SQL = SQL + "Produto" + ", " + Chr(13)
        SQL = SQL + "Fornecedor" + ", " + Chr(13)
        SQL = SQL + "Documento" + ", " + Chr(13)
        SQL = SQL + "Modelo" + ", " + Chr(13)
        SQL = SQL + "Serie" + ", " + Chr(13)
        SQL = SQL + "ChaveNfe" + ", " + Chr(13)
        SQL = SQL + "ItemNf" + ", " + Chr(13)
        SQL = SQL + "ValorCredito" + ", " + Chr(13)
        SQL = SQL + "ValorCreditoSt" + ", " + Chr(13)
        SQL = SQL + "ValorCreditoCt" + ", " + Chr(13)
        SQL = SQL + "ValorCreditoDa" + ", " + Chr(13)
        SQL = SQL + "ValorIcmsDifal" + ", " + Chr(13)
        SQL = SQL + "Parcela" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro.Text) + ", " + Chr(13)            'Registro
        SQL = SQL + MSqlStr(TxtGridComponente(0)) + ", " + Chr(13)        'Sequencia
        SQL = SQL + MSqlDat(TxtGridComponente(1)) + ", " + Chr(13)        'DataEntrada
        SQL = SQL + MSqlStr(TxtGridComponente(2)) + ", " + Chr(13)        'Produto
        SQL = SQL + MSqlStr(TxtGridComponente(4)) + ", " + Chr(13)        'Fornecedor
        SQL = SQL + MSqlStr(TxtGridComponente(6)) + ", " + Chr(13)        'Documento
        SQL = SQL + MSqlStr(TxtGridComponente(7)) + ", " + Chr(13)        'Modelo
        SQL = SQL + MSqlStr(TxtGridComponente(8)) + ", " + Chr(13)        'Serie
        SQL = SQL + MSqlStr(TxtGridComponente(9)) + ", " + Chr(13)        'ChaveNfe
        SQL = SQL + MSqlNum(TxtGridComponente(10)) + ", " + Chr(13)       'ItemNf
        SQL = SQL + MSqlNum(TxtGridComponente(11)) + ", " + Chr(13)       'ValorCredito
        SQL = SQL + MSqlNum(TxtGridComponente(12)) + ", " + Chr(13)       'ValorCreditoSt
        SQL = SQL + MSqlNum(TxtGridComponente(13)) + ", " + Chr(13)       'ValorCreditoCt
        SQL = SQL + MSqlNum(TxtGridComponente(14)) + ", " + Chr(13)       'ValorCreditoDa
        SQL = SQL + MSqlNum(TxtGridComponente(15)) + ", " + Chr(13)       'ValorIcmsDifal
        SQL = SQL + MSqlNum(TxtGridComponente(16)) + ") " + Chr(13)       'Parcela
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayComponente
    '****************************************************************************************************************************
    For A = 0 To 16
        TxtGridComponente(A) = ""
    Next A
    
    TxtGridComponente(0).SetFocus
End Sub
Private Sub DisplayComponente()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " LivCiapComponenteTmp.Sequencia As " + DBGridComponente.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapComponenteTmp.DataEntrada As " + DBGridComponente.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapComponenteTmp.Produto As " + DBGridComponente.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CadProduto.NomeComplementar As " + DBGridComponente.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapComponenteTmp.Fornecedor As " + DBGridComponente.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " CadFornecedor.Nome As " + DBGridComponente.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapComponenteTmp.Documento As " + DBGridComponente.Columns(6).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapComponenteTmp.Modelo As " + DBGridComponente.Columns(7).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapComponenteTmp.Serie As " + DBGridComponente.Columns(8).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapComponenteTmp.ChaveNfe As " + DBGridComponente.Columns(9).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapComponenteTmp.ItemNf As " + DBGridComponente.Columns(10).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapComponenteTmp.ValorCredito As " + DBGridComponente.Columns(11).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapComponenteTmp.ValorCreditoSt As " + DBGridComponente.Columns(12).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapComponenteTmp.ValorCreditoCt As " + DBGridComponente.Columns(13).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapComponenteTmp.ValorCreditoDa As " + DBGridComponente.Columns(14).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapComponenteTmp.ValorIcmsDifal As " + DBGridComponente.Columns(15).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapComponenteTmp.Parcela As " + DBGridComponente.Columns(16).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivCiapComponenteTmp LivCiapComponenteTmp" + " ," + Chr(13)
    SQL = SQL + " CadProduto" + " ," + Chr(13)
    SQL = SQL + " CadFornecedor"
    SQL = SQL + " WHERE LivCiapComponenteTmp.Produto = CadProduto.Codigo " + Chr(13)
    SQL = SQL + " AND LivCiapComponenteTmp.Fornecedor = CadFornecedor.Codigo (+) " + Chr(13)
    SQL = SQL + " ORDER BY LivCiapComponenteTmp.Sequencia"
    '****************************************************************************************************************************
    ListaComponente.Clear
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        '************************************************************************************************************************
        While Not (TblCons.EOF)
            Ms = TblCons("Sequencia") + " "
            Ms = Ms + TblCons("Produto") + " " + MLeftSt(TblCons("NomeProduto"), 28) + " "
            Ms = Ms + TblCons("Fornecedor") + " " + MLeftSt(TblCons("NomeFornecedor"), 23) + " "
            Ms = Ms + MLeftSt(TblCons("Documento"), 10)
            Ms = Ms + PFormat(TblCons("ValorCredito"), "99999#,##")
            ListaComponente.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivCiapComponente.Close
    On Error GoTo 0
    TblGridLivCiapComponente.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridComponente.DataSource = TblGridLivCiapComponente
    If Not (TblGridLivCiapComponente.EOF) Then TblGridLivCiapComponente.MoveLast
    '****************************************************************************************************************************
    CmdComponenteScroll.Min = 1
    If TblGridLivCiapComponente.RecordCount > 2 Then
        CmdComponenteScroll.Max = TblGridLivCiapComponente.RecordCount
    Else
        CmdComponenteScroll.Max = 2
    End If
    CmdComponenteScroll.Value = CmdComponenteScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdComponenteFirst_Click()
    On Error Resume Next
    If Not (TblGridLivCiapComponente.EOF) Then TblGridLivCiapComponente.MoveFirst
    CmdComponenteFirst.SetFocus
    '****************************************************************************************************************************
    CmdComponenteScroll.Min = 1
    CmdComponenteScroll.Value = 1
    CmdComponenteDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdComponentePrevious_Click()
    On Error Resume Next
    If Not TblGridLivCiapComponente.BOF Then TblGridLivCiapComponente.MovePrevious
    If DBGridComponente.Row < 0 Then TblGridLivCiapComponente.MoveFirst
    CmdComponentePrevious.SetFocus
    '****************************************************************************************************************************
    If CmdComponenteScroll.Value > CmdComponenteScroll.Min Then CmdComponenteScroll.Value = CmdComponenteScroll.Value - 1
    CmdComponenteDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdComponenteNext_Click()
    On Error Resume Next
    If Not TblGridLivCiapComponente.EOF Then TblGridLivCiapComponente.MoveNext
    If DBGridComponente.Row < 0 Then TblGridLivCiapComponente.MoveLast
    CmdComponenteNext.SetFocus
    '****************************************************************************************************************************
    If CmdComponenteScroll.Value > CmdComponenteScroll.Min Then CmdComponenteScroll.Value = CmdComponenteScroll.Value + 1
    CmdComponenteDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdComponenteLast_Click()
    On Error Resume Next
    If Not (TblGridLivCiapComponente.EOF) Then TblGridLivCiapComponente.MoveLast
    CmdComponenteLast.SetFocus
    '****************************************************************************************************************************
    CmdComponenteScroll.Min = 1
    CmdComponenteScroll.Value = CmdComponenteScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdComponenteScroll_Scroll()
    On Error Resume Next
    If Not (TblGridLivCiapComponente.EOF) Then TblGridLivCiapComponente.MoveFirst
    For A = 1 To CmdComponenteScroll.Value - 1
        If Not TblGridLivCiapComponente.EOF Then TblGridLivCiapComponente.MoveNext
    Next A
    If DBGridComponente.Row < 0 Then TblGridLivCiapComponente.MoveLast
    CmdComponenteDisp
End Sub
Private Sub CmdComponenteDisp()
    On Error Resume Next
    ColunaComponenteSel = DBGridComponente.Columns(DBGridComponente.SelStartCol).DataField
    CmdComponente(2).ToolTipText = "Classificar por " + ColunaComponenteSel
    On Error Resume Next
    For A = 0 To 16
        TxtGridComponente(A) = DBGridComponente.Columns(A)
    Next A
End Sub
Private Sub DBGridComponente_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaComponenteSel = DBGridComponente.Columns(DBGridComponente.SelStartCol).DataField
    CmdComponente(2).ToolTipText = "Classificar por " + ColunaComponenteSel
    On Error Resume Next
    For A = 0 To 16
        TxtGridComponente(A) = DBGridComponente.Columns(A)
    Next A
    TxtGridComponente(0).SetFocus
End Sub
Private Sub TxtGridComponente_GotFocus(Index As Integer)
    If Index = 0 Then
        TxtGridComponente(0).ToolTipText = "Sequencial automático - Branquear para sair"
        If (TxtGridComponente(Index).Text = "" Or Val(TxtGridComponente(Index).Text) = 0) Then
            SQL = "SELECT Max(Sequencia) FROM " + "T" + UsuarioCodigo + "_LivCiapComponenteTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons(0)) Then
                Sequencial = 1
            Else
                Sequencial = TblCons(0) + 1
            End If
            Set TblCons = Nothing
            TxtGridComponente(0) = MFormat(Sequencial, "##########")
        End If
        SQL = "SELECT AprBemComp FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) = "B" Then
            TxtGridComponente(15).Locked = True
            TxtGridComponente(15).Text = 0
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    If Index = 2 Or Index = 4 Then
        MensStatusBar "[F1]-Grid"
    End If
    If Index = 1 Then
        If (TxtGridComponente(Index).Text = "" Or Val(TxtGridComponente(Index).Text) = 0) Then
            TxtGridComponente(Index).Text = CStr(TblWorkEmp("Data"))
        End If
    End If
    If Index = 8 Then
        If TxtGridComponente(7).Text = "55" Then TxtGridComponente(9).Locked = False
        If TxtGridComponente(7).Text <> "55" Then TxtGridComponente(9).Locked = True
    End If
    If Index = 10 Then
        If TxtGridComponente(7).Text = "55" And Len(TxtGridComponente(9)) <> 44 Then
            TxtGridComponente(9).SetFocus
        End If
    End If
    If Index = 15 Then
        TxtGridComponente(15).ToolTipText = "Parcela do Componente - Somente para Apropriação do CIAP por Componente"
    End If
    '****************************************************************************************************************************
    TxtGridComponente(Index).SelStart = 0
    TxtGridComponente(Index).SelLength = Len(TxtGridComponente(Index).Text)
    TxtGridComponente(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridComponente(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollComponente.Value = ScrollPosicao
    FraComponenteNavega.Left = -ScrollComponente.Value
End Sub
Private Sub TxtGridComponente_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 2 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridComponente(Index).Text = ""
            FocoPoint = True
            Set Foco = Me.TxtGridComponente(Index)
            FrmGridCadProduto.Show
        End If
    End If
    If Index = 4 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridComponente(Index).Text = ""
            FocoPoint = True
            Set Foco = Me.TxtGridComponente(Index)
            FrmGridCadFornecedor.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridComponente_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridComponente(0).Text = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 2 Then TxtGridComponente(4).SetFocus: Exit Sub
        If Index = 4 Then TxtGridComponente(6).SetFocus: Exit Sub
        If Index = 16 Then
            CmdComponente(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridComponente_LostFocus(Index As Integer)
    Dim Masc(16) As String
    Masc(0) = "##########"              'Sequencia
    Masc(1) = "##/##/####"              'DataEntrada
    Masc(2) = "#####-#"                 'Produto
    Masc(3) = ""                        'Nome
    Masc(4) = "#####-#"                 'Fornecedor
    Masc(5) = ""                        'Nome
    Masc(6) = "######"                  'Documento
    Masc(7) = ""                        'Modelo
    Masc(8) = ""                        'Serie
    Masc(9) = ""                        'ChaveNfe
    Masc(10) = "99#"                    'ItemNf
    Masc(11) = "99999999#,##"           'ValorCredito
    Masc(12) = "99999999#,##"           'ValorCreditoSt
    Masc(13) = "99999999#,##"           'ValorCreditoCt
    Masc(14) = "99999999#,##"           'ValorCreditoDa
    Masc(15) = "99999999#,##"           'ValorIcmsDifal
    Masc(16) = ""                       'Parcela
    TxtGridComponente(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridComponente(0).Text = "" And FocoPoint = False Then
        For A = 0 To 16
            TxtGridComponente(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridComponente(Index).Text) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridComponente(Index): Mascara: TxtGridComponente(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " LivCiapComponenteTmp.Sequencia As " + DBGridComponente.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapComponenteTmp.DataEntrada As " + DBGridComponente.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapComponenteTmp.Produto As " + DBGridComponente.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " CadProduto.NomeComplementar As " + DBGridComponente.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapComponenteTmp.Fornecedor As " + DBGridComponente.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " CadFornecedor.Nome As " + DBGridComponente.Columns(5).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapComponenteTmp.Documento As " + DBGridComponente.Columns(6).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapComponenteTmp.Modelo As " + DBGridComponente.Columns(7).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapComponenteTmp.Serie As " + DBGridComponente.Columns(8).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapComponenteTmp.ChaveNfe As " + DBGridComponente.Columns(9).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapComponenteTmp.ItemNf As " + DBGridComponente.Columns(10).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapComponenteTmp.ValorCredito As " + DBGridComponente.Columns(11).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapComponenteTmp.ValorCreditoSt As " + DBGridComponente.Columns(12).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapComponenteTmp.ValorCreditoCt As " + DBGridComponente.Columns(13).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapComponenteTmp.ValorCreditoDa As " + DBGridComponente.Columns(14).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapComponenteTmp.ValorIcmsDifal As " + DBGridComponente.Columns(15).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapComponenteTmp.Parcela As " + DBGridComponente.Columns(16).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivCiapComponenteTmp LivCiapComponenteTmp" + " ," + Chr(13)
            SQL = SQL + " CadProduto" + " ," + Chr(13)
            SQL = SQL + " CadFornecedor"
            SQL = SQL + " WHERE LivCiapComponenteTmp.Produto = CadProduto.Codigo " + Chr(13)
            SQL = SQL + " AND LivCiapComponenteTmp.Fornecedor = CadFornecedor.Codigo " + Chr(13)
            SQL = SQL + " AND  LivCiapComponenteTmp.Sequencia = " + MSqlStr(TxtGridComponente(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 16
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridComponente(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridComponente(A): Mascara: TxtGridComponente(A) = MascRet
                        End If
                    Else
                        TxtGridComponente(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
        If Index = 2 Then
            SQL = "SELECT NomeComplementar FROM CadProduto " + Chr(13)
            SQL = SQL + "WHERE " + Chr(13)
            SQL = SQL + "Codigo = " + MSqlStr(TxtGridComponente(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                MsgBox "Produto Não Cadastrado", vbInformation, "Atenção !!!"
                TxtGridComponente(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            Else
                TxtGridComponente(Index + 1) = TblCons("NomeComplementar")
                Set TblCons = Nothing
            End If
        End If
        If Index = 4 Then
            SQL = "SELECT Nome FROM CadFornecedor " + Chr(13)
            SQL = SQL + "WHERE " + Chr(13)
            SQL = SQL + "Codigo = " + MSqlStr(TxtGridComponente(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                MsgBox "Fornecedor Não Cadastrado", vbInformation, "Atenção !!!"
                TxtGridComponente(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            Else
                TxtGridComponente(Index + 1) = TblCons("Nome")
                Set TblCons = Nothing
            End If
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
    If TxtRegistro = "" Then Exit Sub
    If ColunaItemSel = "" Then ColunaItemSel = "MesAno"
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " LivCiapCafItemTmp.MesAno As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapCafItemTmp.Fator As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapCafItemTmp.Base As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapCafItemTmp.ValorCreditadoOk As " + DBGridItem.Columns(3).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " LivCiapCafItemTmp"
        '************************************************************************************************************************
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
            SQL = SQL + " ORDER BY " + ColClass + ",SUBSTR(LivCiapCafItemTmp.MesAno,3,2),SUBSTR(LivCiapCafItemTmp.MesAno,1,2)"
        Else
            SQL = SQL + " ORDER BY SUBSTR(LivCiapCafItemTmp.MesAno,3,2),SUBSTR(LivCiapCafItemTmp.MesAno,1,2)"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridLivCiapCafItem.Close
        On Error GoTo 0
        TblGridLivCiapCafItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridItem.DataSource = TblGridLivCiapCafItem
        If Not (TblGridLivCiapCafItem.EOF) Then TblGridLivCiapCafItem.MoveFirst
        '************************************************************************************************************************
        CmdItemDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridItem(0) = "" Then
        TxtGridItem(0).SetFocus
        Exit Sub
    End If
    If TxtGridItem(0) = "" Then TxtGridItem(0).SetFocus: Exit Sub
    If TxtGridItem(1) = "" Then TxtGridItem(1).SetFocus: Exit Sub
    If TxtGridItem(2) = "" Then TxtGridItem(2).SetFocus: Exit Sub
    If TxtGridItem(3) = "" Then TxtGridItem(3).SetFocus: Exit Sub
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para AS Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivCiapCafItemTmp " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " MesAno = " + MSqlStr(TxtGridItem(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO LivCiapCafItemTmp (" + Chr(13)
        SQL = SQL + " Registro" + ", " + Chr(13)
        SQL = SQL + " Empresa" + ", " + Chr(13)
        SQL = SQL + " MesAno" + ", " + Chr(13)
        SQL = SQL + " Fator" + ", " + Chr(13)
        SQL = SQL + " Base" + ", " + Chr(13)
        SQL = SQL + " ValorCreditadoOk" + ") " + Chr(13)
        SQL = SQL + " VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridItem(0)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridItem(1)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridItem(2)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridItem(3)) + ") " + Chr(13)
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
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " LivCiapCafItemTmp.MesAno As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapCafItemTmp.Fator As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapCafItemTmp.Base As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapCafItemTmp.ValorCreditadoOk As " + DBGridItem.Columns(3).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " LivCiapCafItemTmp"
    SQL = SQL + " ORDER BY SUBSTR(LivCiapCafItemTmp.MesAno,3,2),SUBSTR(LivCiapCafItemTmp.MesAno,1,2)"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivCiapCafItem.Close
    On Error GoTo 0
    TblGridLivCiapCafItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridLivCiapCafItem
    If Not (TblGridLivCiapCafItem.EOF) Then TblGridLivCiapCafItem.MoveLast
    '****************************************************************************************************************************
    CmdItemScroll.Min = 1
    If TblGridLivCiapCafItem.RecordCount > 2 Then
        CmdItemScroll.Max = TblGridLivCiapCafItem.RecordCount
    Else
        CmdItemScroll.Max = 2
    End If
    CmdItemScroll.Value = CmdItemScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemFirst_Click()
    On Error Resume Next
    If Not (TblGridLivCiapCafItem.EOF) Then TblGridLivCiapCafItem.MoveFirst
    CmdItemFirst.SetFocus
    '****************************************************************************************************************************
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = 1
    CmdItemDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemPrevious_Click()
    On Error Resume Next
    If Not TblGridLivCiapCafItem.BOF Then TblGridLivCiapCafItem.MovePrevious
    If DBGridItem.Row < 0 Then TblGridLivCiapCafItem.MoveFirst
    CmdItemPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value - 1
    CmdItemDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemNext_Click()
    On Error Resume Next
    If Not TblGridLivCiapCafItem.EOF Then TblGridLivCiapCafItem.MoveNext
    If DBGridItem.Row < 0 Then TblGridLivCiapCafItem.MoveLast
    CmdItemNext.SetFocus
    '****************************************************************************************************************************
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value + 1
    CmdItemDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemLast_Click()
    On Error Resume Next
    If Not (TblGridLivCiapCafItem.EOF) Then TblGridLivCiapCafItem.MoveLast
    CmdItemLast.SetFocus
    '****************************************************************************************************************************
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = CmdItemScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemScroll_Scroll()
    On Error Resume Next
    If Not (TblGridLivCiapCafItem.EOF) Then TblGridLivCiapCafItem.MoveFirst
    For A = 1 To CmdItemScroll.Value - 1
        If Not TblGridLivCiapCafItem.EOF Then TblGridLivCiapCafItem.MoveNext
    Next A
    If DBGridItem.Row < 0 Then TblGridLivCiapCafItem.MoveLast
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
        If Index = 3 Then
            CmdItem(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridItem_LostFocus(Index As Integer)
    Dim Masc(3) As String
    Masc(0) = "####"                    'MesAno
    Masc(1) = "99999999#,########"      'Fator
    Masc(2) = "999999999999#,##"        'Base
    Masc(3) = "999999999999#,##"        'ValorCreditadoOk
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
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " LivCiapCafItemTmp.MesAno As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapCafItemTmp.Fator As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapCafItemTmp.Base As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapCafItemTmp.ValorCreditadoOk As " + DBGridItem.Columns(3).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " LivCiapCafItemTmp"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " LivCiapCafItemTmp.MesAno = " + MSqlStr(TxtGridItem(Index))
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
            End If
            Set TblCons = Nothing
        End If
        If Index = 0 Then
            If Left(TxtGridItem(Index), 2) < "01" Or Left(TxtGridItem(Index), 2) > "12" Then
                MsgBox "Mês Invalido", vbExclamation, "Atenção !!!"
                TxtGridItem(Index).SetFocus
                Exit Sub
            End If
        End If
    End If
End Sub
Private Sub CalculoGeral()
    '****************************************************************************************************************************
    Desativa_Botao
    '****************************************************************************************************************************
    '***************************************************** ITEM *****************************************************************
    '****************************************************************************************************************************
    VerificaExisteFatorExt
    If DatasFator <> "" Then
        MsgBox "Foi identificado movimento para crédito extemporâneo e não existe fator para o(s) mês(es)/ano " + DatasFator + " verifique!", vbExclamation, "Atenção !!!"
    End If
    '****************************************************************************************************************************
    SQL = " DELETE LivCiapCafItem" + Chr(13)
    SQL = SQL + " WHERE MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Registro IN (SELECT Registro FROM LivCiapCaf WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")"
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    SQL = "SELECT Count(*) FROM LivCiapCaf WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = TblCons(0)
    Set TblCons = Nothing
    '************************************************************************************************************************
    SQL = "SELECT * FROM LivCiapCaf WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + "  ORDER BY Registro"
    Set TblLivCiapCaf = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivCiapCaf.EOF) Then
        TblLivCiapCaf.MoveFirst
        While Not (TblLivCiapCaf.EOF)
            Termometro.Value = Termometro.Value + 1: DoEvents
            Ler_Tabela
            DoEvents
            '****************************************************************************************************************
            Calcular
            '****************************************************************************************************************
            Gravar_Tabela
            '****************************************************************************************************************
            TblLivCiapCaf.MoveNext
        Wend
    End If
    Set TblLivCiapCaf = Nothing
    Termometro.Visible = False
    '****************************************************************************************************************************
    Ativa_Botao
    '****************************************************************************************************************************
End Sub
Private Sub VerificaExisteFatorExt()
        Dim DataFator(0 To 500) As String
        Screen.MousePointer = vbHourglass
        DatasFator = ""
        SQL = "SELECT * FROM ( " + Chr(13)
        SQL = SQL + " SELECT MIN(TO_CHAR(ExtemporaneoInicial, 'YYMM')) AS Inicio, MAX(TO_CHAR(ExtemporaneoFinal, 'YYMM')) AS Fim FROM CafBens" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND ExtemporaneoInicial IS NOT NULL" + Chr(13)
        SQL = SQL + " AND ExtemporaneoFinal IS NOT NULL) A" + Chr(13)
        SQL = SQL + " WHERE Inicio IS NOT NULL " + Chr(13)
        SQL = SQL + " AND Fim IS NOT NULL " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            Cont = TblCons("Fim") - TblCons("Inicio")
            DataInicial = TblCons("Inicio")
            DataFator(0) = TblCons("Inicio")
            For A = 1 To Cont
                If (DataInicial = TblCons("Fim")) Then
                    Exit For
                End If
                If (Right(DataInicial, 2) + 1 = 13) Then
                    DataInicial = Left(DataInicial, 2) + 1
                    DataInicial = CStr(DataInicial) + "01"
                    DataFator(A) = DataInicial
                    GoTo 321
                End If
                DataInicial = DataInicial + 1
                DataFator(A) = DataInicial
321
            Next A
            For A = 0 To 500
                If DataFator(A) = "" Then
                    Exit For
                End If
                SQL = " SELECT * FROM LivCiapFatorItem"
                SQL = SQL + " WHERE EMPRESA = " + MSqlStr(TblWorkEmp("Empresa"))
                SQL = SQL + " AND MESANO = " + MSqlStr(CStr(Right(DataFator(A), 2)) + CStr(Left(DataFator(A), 2)))
                Set TblVerificaFator = AbreTabela.SqlSELECT(SQL)
                If (TblVerificaFator.EOF) Then
                    DatasFator = DatasFator + CStr(Right(DataFator(A), 2)) + CStr(Left(DataFator(A), 2)) + ", "
                End If
            Next A
        End If
End Sub
Private Sub Calcular()
    Dim DataExt(0 To 500) As String
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DELETE LivCiapCafItemTmp" + Chr(13)
    SQL = SQL + " WHERE SUBSTR(MesAno,3,2)||SUBSTR(MesAno,1,2) >=" + MSqlStr(Format(TblWorkEmp("Data"), "YYMM"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CafBens " + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
    SQL = SQL + " AND ExtemporaneoInicial IS NOT NULL " + Chr(13)
    SQL = SQL + " AND ExtemporaneoFinal IS NOT NULL " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        SQL = " DELETE LivCiapCafItemTmp " + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
        SQL = SQL + " AND Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
        SQL = SQL + " AND SUBSTR(MesAno,3,2)||SUBSTR(MesAno,1,2) BETWEEN " + MSqlStr(Format(TblCons("ExtemporaneoInicial"), "YYMM")) + Chr(13)
        SQL = SQL + " AND " + MSqlStr(Format(TblCons("ExtemporaneoFinal"), "YYMM")) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = "DELETE LivCiapMovTmp" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND    Data >= " + MSqlDat(MDataPri(TblWorkEmp("Data")))
    AbreTabela.SqlSELECT (SQL)
    SQL = "DELETE LivCiapMov" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND    Data >= " + MSqlDat(MDataPri(TblWorkEmp("Data")))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    MesBase = Format(TxtDataEntrada, "MMYY")
    '****************************************************************************************************************************
    ValorBase = MVal(LblTotalCredito)
    QtdMeses = 0
1000
    '****************************************************************************************************************************
    QtdMeses = QtdMeses + 1
    '****************************************************************************************************************************
    SQL = "SELECT MesAno" + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " LivCiapCafItemTmp"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " MesAno = " + MSqlStr(MesBase)
    Set TblConsDed = AbreTabela.SqlSELECT(SQL)
    If TblConsDed.EOF Then
        SQL = "SELECT * FROM LivCiapFatorItem " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Codigo = " + MSqlStr(TxtParcela) + Chr(13)
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        SQL = SQL + " AND MesAno = " + MSqlStr(MesBase)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            SQL = "INSERT INTO LivCiapCafItemTmp (" + Chr(13)
            SQL = SQL + " Registro" + ", " + Chr(13)
            SQL = SQL + " Empresa" + ", " + Chr(13)
            SQL = SQL + " MesAno" + ", " + Chr(13)
            SQL = SQL + " Fator" + ", " + Chr(13)
            SQL = SQL + " Base" + ", " + Chr(13)
            SQL = SQL + " ValorCreditadoOk" + ") " + Chr(13)
            SQL = SQL + " VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
            SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
            SQL = SQL + MSqlStr(MesBase) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblCons("Fator")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(LblTotalCredito) + ", " + Chr(13)
            ValorDeduzido = Round(MVal(LblTotalCredito) / MVal(TxtParcela) * TblCons("Fator"), 2)
            If ValorDeduzido > ValorBase Then
                ValorDeduzido = ValorBase
            End If
            SQL = SQL + MSqlNum(ValorDeduzido) + ") " + Chr(13)
            ValorBase = ValorBase - ValorDeduzido
            AbreTabela.SqlSELECT (SQL)
            If ValorBase <= 0.001 Then GoTo 2000
        End If
        Set TblCons = Nothing
        '********************************************************************************************************************
        'Extemporaneo
        '********************************************************************************************************************
        SQL = " SELECT TO_CHAR(ExtemporaneoInicial, 'YYMM') AS Inicio, TO_CHAR(ExtemporaneoFinal, 'YYMM') AS Fim FROM CafBens" + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
        SQL = SQL + " AND Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
        SQL = SQL + " AND ExtemporaneoInicial IS NOT NULL" + Chr(13)
        SQL = SQL + " AND ExtemporaneoFinal IS NOT NULL" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        'IDENTIFICANDO DATAS PARA INSERÇÃO
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            Cont = TblCons("Fim") - TblCons("Inicio")
            DataInicial = TblCons("Inicio")
            DataExt(0) = TblCons("Inicio")
            For A = 1 To Cont
                If (DataInicial = TblCons("Fim")) Then
                    Exit For
                End If
                If (Right(DataInicial, 2) + 1 = 13) Then
                    DataInicial = Left(DataInicial, 2) + 1
                    DataInicial = CStr(DataInicial) + "01"
                    DataExt(A) = DataInicial
                    GoTo 321
                End If
                DataInicial = DataInicial + 1
                DataExt(A) = DataInicial
321
            Next A
            For A = 0 To 500
                If DataExt(A) = "" Then
                    Exit For
                End If
                SQL = "SELECT * FROM LivCiapFatorItem " + Chr(13)
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Codigo = " + MSqlStr(TxtParcela) + Chr(13)
                SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
                SQL = SQL + " AND SUBSTR(MesAno,3,2)||SUBSTR(MesAno,1,2) = " + MSqlStr(DataExt(A))
                Set TblConsFat = AbreTabela.SqlSELECT(SQL)
                If (TblConsFat.EOF) Then
                    'MsgBox "Não Existe Fator para o Mês : " + Right(DataExt(A), 2) + Left(DataExt(A), 2), vbExclamation, "Atenção !!!"
                    GoTo 322
                End If
                If Not (TblConsFat.EOF) Then
                    SQL = "INSERT INTO LivCiapCafItemTmp (" + Chr(13)
                    SQL = SQL + " Registro" + ", " + Chr(13)
                    SQL = SQL + " Empresa" + ", " + Chr(13)
                    SQL = SQL + " MesAno" + ", " + Chr(13)
                    SQL = SQL + " Fator" + ", " + Chr(13)
                    SQL = SQL + " Base" + ", " + Chr(13)
                    SQL = SQL + " ValorCreditadoOk" + ") " + Chr(13)
                    SQL = SQL + " VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
                    SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
                    SQL = SQL + MSqlStr(CStr(Right(DataExt(A), 2)) + CStr(Left(DataExt(A), 2))) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(TblConsFat("Fator")) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(LblTotalCredito) + ", " + Chr(13)
                    ValorDeduzido = Round(MVal(LblTotalCredito) / MVal(TxtParcela) * TblConsFat("Fator"), 2)
                    If ValorDeduzido > ValorBase Then
                        ValorDeduzido = ValorBase
                    End If
                    SQL = SQL + MSqlNum(ValorDeduzido) + ") " + Chr(13)
                    ValorBase = ValorBase - ValorDeduzido
                    AbreTabela.SqlSELECT (SQL)
                    If ValorBase <= 0.001 Then GoTo 2000
                End If
                Set TblCons = Nothing
322
            Next A
        End If
        '********************************************************************************************************************
    End If
    If QtdMeses = MVal(TxtParcela) Then GoTo 2000
    MesBase = MDataPrx(MesBase)
    If Right(MesBase, 2) + Left(MesBase, 2) <= Format(TblWorkEmp("Data"), "YYMM") Then GoTo 1000
2000
        '************************************************************************************************************************
        SQL = "SELECT COUNT(*) AS Meses,SUM(ValorCreditadoOk) AS ValorCreditadoOk " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " LivCiapCafItemTmp"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MascTip = "99#": MascCpo = TblCons("Meses"): Mascara: TxtMeses = MascRet
        MascTip = "999999999999#,##": MascCpo = MNull(TblCons("ValorCreditadoOk")): Mascara: TxtValorCreditoOk = MascRet
        Set TblCons = Nothing
        '************************************************************************************************************************
        DisplayItem
        '************************************************************************************************************************
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
'********************************************************************************************************************************
'************************************************* MOV **************************************************************************
'********************************************************************************************************************************
Private Sub CmdMov_GotFocus(Index As Integer)
    ScrollMov.Value = 0
    FraMovNavega.Left = 0
End Sub
Private Sub CmdMov_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdMov_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdMov(Index).SetFocus
End Sub
Private Sub CmdMov_Click(Index As Integer)
    If TxtRegistro = "" Then Exit Sub
    If ColunaMovSel = "" Then ColunaMovSel = "Sequencia"
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " LivCiapMovTmp.Sequencia As " + DBGridMov.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapMovTmp.Empresa As " + DBGridMov.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapMovTmp.Data As " + DBGridMov.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapMovTmp.Tipo As " + DBGridMov.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapTipo.Descricao As " + DBGridMov.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapMovTmp.Produto As " + DBGridMov.Columns(5).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapMovTmp.Parcela As " + DBGridMov.Columns(6).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapMovTmp.Inicial As " + DBGridMov.Columns(7).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapMovTmp.Debito As " + DBGridMov.Columns(8).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapMovTmp.Credito As " + DBGridMov.Columns(9).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapMovTmp.Final As " + DBGridMov.Columns(10).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapMovTmp.Observacao As " + DBGridMov.Columns(11).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " LivCiapMovTmp" + " ," + Chr(13)
        SQL = SQL + " LivCiapTipo"
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " LivCiapMovTmp.Tipo = LivCiapTipo.Codigo " + Chr(13)
        '************************************************************************************************************************
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaMovSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaMovSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",LivCiapMovTmp.Sequencia"
        Else
            SQL = SQL + " ORDER BY LivCiapMovTmp.Sequencia"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridLivCiapMov.Close
        On Error GoTo 0
        TblGridLivCiapMov.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridMov.DataSource = TblGridLivCiapMov
        If Not (TblGridLivCiapMov.EOF) Then TblGridLivCiapMov.MoveFirst
        '************************************************************************************************************************
        CmdMovDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    '****************************************************************************************************************************
    DisplayMov
    '****************************************************************************************************************************
End Sub
Private Sub DisplayMov()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " LivCiapMovTmp.Sequencia As " + DBGridMov.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapMovTmp.Empresa As " + DBGridMov.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapMovTmp.Data As " + DBGridMov.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapMovTmp.Tipo As " + DBGridMov.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapTipo.Descricao As " + DBGridMov.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapMovTmp.Produto As " + DBGridMov.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapMovTmp.Parcela As " + DBGridMov.Columns(6).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapMovTmp.Inicial As " + DBGridMov.Columns(7).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapMovTmp.Debito As " + DBGridMov.Columns(8).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapMovTmp.Credito As " + DBGridMov.Columns(9).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapMovTmp.Final As " + DBGridMov.Columns(10).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapMovTmp.Observacao As " + DBGridMov.Columns(11).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " LivCiapMovTmp" + " ," + Chr(13)
    SQL = SQL + " LivCiapTipo"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " LivCiapMovTmp.Tipo = LivCiapTipo.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY LivCiapMovTmp.Data,LivCiapMovTmp.Sequencia"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivCiapMov.Close
    On Error GoTo 0
    TblGridLivCiapMov.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridMov.DataSource = TblGridLivCiapMov
    If Not (TblGridLivCiapMov.EOF) Then TblGridLivCiapMov.MoveLast
    '****************************************************************************************************************************
    CmdMovScroll.Min = 1
    If TblGridLivCiapMov.RecordCount > 2 Then
        CmdMovScroll.Max = TblGridLivCiapMov.RecordCount
    Else
        CmdMovScroll.Max = 2
    End If
    CmdMovScroll.Value = CmdMovScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdMovFirst_Click()
    On Error Resume Next
    If Not (TblGridLivCiapMov.EOF) Then TblGridLivCiapMov.MoveFirst
    CmdMovFirst.SetFocus
    '****************************************************************************************************************************
    CmdMovScroll.Min = 1
    CmdMovScroll.Value = 1
    CmdMovDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdMovPrevious_Click()
    On Error Resume Next
    If Not TblGridLivCiapMov.BOF Then TblGridLivCiapMov.MovePrevious
    If DBGridMov.Row < 0 Then TblGridLivCiapMov.MoveFirst
    CmdMovPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdMovScroll.Value > CmdMovScroll.Min Then CmdMovScroll.Value = CmdMovScroll.Value - 1
    CmdMovDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdMovNext_Click()
    On Error Resume Next
    If Not TblGridLivCiapMov.EOF Then TblGridLivCiapMov.MoveNext
    If DBGridMov.Row < 0 Then TblGridLivCiapMov.MoveLast
    CmdMovNext.SetFocus
    '****************************************************************************************************************************
    If CmdMovScroll.Value > CmdMovScroll.Min Then CmdMovScroll.Value = CmdMovScroll.Value + 1
    CmdMovDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdMovLast_Click()
    On Error Resume Next
    If Not (TblGridLivCiapMov.EOF) Then TblGridLivCiapMov.MoveLast
    CmdMovLast.SetFocus
    '****************************************************************************************************************************
    CmdMovScroll.Min = 1
    CmdMovScroll.Value = CmdMovScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdMovScroll_Scroll()
    On Error Resume Next
    If Not (TblGridLivCiapMov.EOF) Then TblGridLivCiapMov.MoveFirst
    For A = 1 To CmdMovScroll.Value - 1
        If Not TblGridLivCiapMov.EOF Then TblGridLivCiapMov.MoveNext
    Next A
    If DBGridMov.Row < 0 Then TblGridLivCiapMov.MoveLast
    CmdMovDisp
End Sub
Private Sub CmdMovDisp()
    On Error Resume Next
    ColunaMovSel = DBGridMov.Columns(DBGridMov.SelStartCol).DataField
    CmdMov(2).ToolTipText = "Classificar por " + ColunaMovSel
    On Error Resume Next
End Sub
Private Sub DBGridMov_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaMovSel = DBGridMov.Columns(DBGridMov.SelStartCol).DataField
    CmdMov(2).ToolTipText = "Classificar por " + ColunaMovSel
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    If DiretoCaf = True Then
        FrmCafBens.Show
        FrmCafBens.Gravar.Enabled = False
        FrmCafBens.TxtClasse.SetFocus
    End If
End Sub
