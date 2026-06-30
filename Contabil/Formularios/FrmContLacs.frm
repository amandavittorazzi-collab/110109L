VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmContLacs 
   Caption         =   "Cadastro do Relatório do Lacs"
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
   Icon            =   "FrmContLacs.frx":0000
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
         Height          =   4275
         Left            =   150
         TabIndex        =   1
         Top             =   150
         Width           =   11085
         _ExtentX        =   19553
         _ExtentY        =   7541
         _Version        =   393216
         Tabs            =   5
         TabsPerRow      =   5
         TabHeight       =   520
         TabCaption(0)   =   "Resumo"
         TabPicture(0)   =   "FrmContLacs.frx":08CA
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "FraPrincipalResumo"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Parte A"
         TabPicture(1)   =   "FrmContLacs.frx":08E6
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FraPrincipalParte_A"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Parte B"
         TabPicture(2)   =   "FrmContLacs.frx":0902
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "FraPrincipalParte_B"
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "Processos"
         TabPicture(3)   =   "FrmContLacs.frx":091E
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "FraPrincipalProcesso"
         Tab(3).ControlCount=   1
         TabCaption(4)   =   "Imp.de Renda-N650"
         TabPicture(4)   =   "FrmContLacs.frx":093A
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "FraPrincipalIR"
         Tab(4).ControlCount=   1
         Begin Threed.SSFrame FraPrincipalProcesso 
            Height          =   3700
            Left            =   -74800
            TabIndex        =   76
            Top             =   400
            Width           =   10700
            _Version        =   65536
            _ExtentX        =   18874
            _ExtentY        =   6526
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
            Begin VB.Frame FraLacsProcessoPrincipal 
               Caption         =   "FraLacsProcessoPrincipal"
               Height          =   3105
               Left            =   120
               TabIndex        =   79
               Top             =   400
               Width           =   10500
               Begin VB.Frame FraLacsProcesso 
                  Caption         =   "FraLacsProcesso"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   80
                  Top             =   150
                  Width           =   10300
                  Begin VB.HScrollBar ScrollLacsProcesso 
                     Height          =   255
                     LargeChange     =   1100
                     Left            =   2700
                     Max             =   6010
                     SmallChange     =   600
                     TabIndex        =   85
                     Top             =   2340
                     Width           =   7400
                  End
                  Begin VB.Frame FraLacsProcessoBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   81
                     Top             =   2300
                     Width           =   1300
                     Begin Threed.SSCommand CmdLacsProcesso 
                        Height          =   300
                        Index           =   0
                        Left            =   0
                        TabIndex        =   82
                        ToolTipText     =   "Incluir/Alterar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContLacs.frx":0956
                     End
                     Begin Threed.SSCommand CmdLacsProcesso 
                        Height          =   300
                        Index           =   1
                        Left            =   300
                        TabIndex        =   83
                        ToolTipText     =   "Excluir"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContLacs.frx":0C70
                     End
                     Begin Threed.SSCommand CmdLacsProcesso 
                        Height          =   300
                        Index           =   2
                        Left            =   600
                        TabIndex        =   84
                        ToolTipText     =   "Classificar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContLacs.frx":0DCA
                     End
                  End
                  Begin VB.Frame FraLacsProcessoBase 
                     Caption         =   "FraLacsProcessoBase"
                     Height          =   2100
                     Left            =   680
                     TabIndex        =   86
                     Top             =   120
                     Width           =   9500
                     Begin VB.Frame FraLacsProcessoNavega 
                        Caption         =   "FraLacsProcessoNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   87
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridLacsProcesso 
                           Bindings        =   "FrmContLacs.frx":1364
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   88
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
                              DataField       =   "Tipo"
                              Caption         =   "Tipo"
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
                              DataField       =   "Processo"
                              Caption         =   "Processo"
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
                              DataField       =   "AB"
                              Caption         =   "A B"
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
                                 ColumnWidth     =   854,929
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
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1995,024
                              EndProperty
                              BeginProperty Column04 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   404,787
                              EndProperty
                           EndProperty
                        End
                     End
                     Begin VB.Frame FraLacsProcessoDados 
                        Caption         =   "                                                                                           FraLacsProcessoDados"
                        Height          =   500
                        Left            =   200
                        TabIndex        =   89
                        Top             =   1500
                        Width           =   13300
                        Begin VB.TextBox TxtGridLacsProcesso 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   4
                           Left            =   1530
                           MaxLength       =   5
                           TabIndex        =   94
                           ToolTipText     =   "Parte A ou B"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacsProcesso 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   3
                           Left            =   1215
                           MaxLength       =   20
                           TabIndex        =   93
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacsProcesso 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   2
                           Left            =   930
                           TabIndex        =   92
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacsProcesso 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           MaxLength       =   1
                           TabIndex        =   91
                           ToolTipText     =   "1-Judicial    2-Administrativo"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacsProcesso 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   360
                           MaxLength       =   5
                           TabIndex        =   90
                           Top             =   0
                           Width           =   280
                        End
                     End
                  End
                  Begin VB.CommandButton CmdLacsProcessoFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLacs.frx":137C
                     Style           =   1  'Graphical
                     TabIndex        =   95
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdLacsProcessoPrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLacs.frx":1C46
                     Style           =   1  'Graphical
                     TabIndex        =   96
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdLacsProcessoNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLacs.frx":2510
                     Style           =   1  'Graphical
                     TabIndex        =   97
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdLacsProcessoLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLacs.frx":2DDA
                     Style           =   1  'Graphical
                     TabIndex        =   98
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin MSComctlLib.Slider CmdLacsProcessoScroll 
                     Height          =   1335
                     Left            =   450
                     TabIndex        =   99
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
            Begin VB.Label LblTit 
               Alignment       =   2  'Center
               Caption         =   $"FrmContLacs.frx":36A4
               ForeColor       =   &H000000FF&
               Height          =   405
               Left            =   720
               TabIndex        =   77
               Top             =   -30
               Width           =   9045
            End
         End
         Begin Threed.SSFrame FraPrincipalParte_B 
            Height          =   3700
            Left            =   -74800
            TabIndex        =   49
            Top             =   400
            Width           =   10700
            _Version        =   65536
            _ExtentX        =   18874
            _ExtentY        =   6526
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
            Begin VB.Frame FraLacsBPrincipal 
               Caption         =   "FraLacsBPrincipal"
               Height          =   3105
               Left            =   120
               TabIndex        =   50
               Top             =   400
               Width           =   10500
               Begin VB.Frame FraLacsB 
                  Caption         =   "FraLacsB"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   51
                  Top             =   150
                  Width           =   10300
                  Begin VB.HScrollBar ScrollLacsB 
                     Height          =   255
                     LargeChange     =   1100
                     Left            =   2700
                     Max             =   6010
                     SmallChange     =   600
                     TabIndex        =   57
                     Top             =   2340
                     Width           =   7400
                  End
                  Begin VB.Frame FraLacsBBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   52
                     Top             =   2300
                     Width           =   1300
                     Begin Threed.SSCommand CmdLacsB 
                        Height          =   300
                        Index           =   0
                        Left            =   0
                        TabIndex        =   54
                        ToolTipText     =   "Incluir/Alterar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContLacs.frx":3781
                     End
                     Begin Threed.SSCommand CmdLacsB 
                        Height          =   300
                        Index           =   1
                        Left            =   300
                        TabIndex        =   138
                        ToolTipText     =   "Excluir"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContLacs.frx":3A9B
                     End
                     Begin Threed.SSCommand CmdLacsB 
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
                        Picture         =   "FrmContLacs.frx":3BF5
                     End
                     Begin Threed.SSCommand CmdLacsB 
                        Height          =   300
                        Index           =   3
                        Left            =   900
                        TabIndex        =   56
                        ToolTipText     =   "Importar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContLacs.frx":418F
                     End
                  End
                  Begin VB.Frame FraLacsBBase 
                     Caption         =   "FraLacsBBase"
                     Height          =   2100
                     Left            =   680
                     TabIndex        =   58
                     Top             =   120
                     Width           =   9500
                     Begin VB.Frame FraLacsBNavega 
                        Caption         =   "FraLacsBNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   59
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridLacsB 
                           Bindings        =   "FrmContLacs.frx":4729
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   60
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
                           ColumnCount     =   11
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
                              DataField       =   "ContLancamento"
                              Caption         =   "ContLancamento"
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
                                 Format          =   "Dd/MM/YYYY"
                                 HaveTrueFalseNull=   0
                                 FirstDayOfWeek  =   0
                                 FirstWeekOfYear =   0
                                 LCID            =   1046
                                 SubFormatType   =   3
                              EndProperty
                           EndProperty
                           BeginProperty Column03 
                              DataField       =   "Anterior"
                              Caption         =   "Anterior"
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
                           BeginProperty Column05 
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
                           BeginProperty Column06 
                              DataField       =   "Atual"
                              Caption         =   "Atual"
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
                              DataField       =   "Classificacao"
                              Caption         =   "Classificacao"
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
                              DataField       =   "Historico"
                              Caption         =   "Historico"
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
                              DataField       =   ""
                              Caption         =   ""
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
                              DataField       =   ""
                              Caption         =   ""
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
                                 ColumnWidth     =   854,929
                              EndProperty
                              BeginProperty Column01 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1305,071
                              EndProperty
                              BeginProperty Column02 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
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
                              BeginProperty Column05 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1200,189
                              EndProperty
                              BeginProperty Column06 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1200,189
                              EndProperty
                              BeginProperty Column07 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1305,071
                              EndProperty
                              BeginProperty Column08 
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   7994,835
                              EndProperty
                              BeginProperty Column09 
                              EndProperty
                              BeginProperty Column10 
                              EndProperty
                           EndProperty
                        End
                     End
                     Begin VB.Frame FraLacsBDados 
                        Caption         =   "                                                                                           FraLacsBDados"
                        Height          =   500
                        Left            =   200
                        TabIndex        =   61
                        Top             =   1500
                        Width           =   13300
                        Begin VB.TextBox TxtGridLacsB 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   8
                           Left            =   2640
                           TabIndex        =   70
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacsB 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   7
                           Left            =   2355
                           TabIndex        =   69
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacsB 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   6
                           Left            =   2070
                           Locked          =   -1  'True
                           TabIndex        =   68
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacsB 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   5
                           Left            =   1785
                           TabIndex        =   67
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacsB 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   4
                           Left            =   1500
                           TabIndex        =   66
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacsB 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   3
                           Left            =   1215
                           Locked          =   -1  'True
                           TabIndex        =   65
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacsB 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   2
                           Left            =   930
                           TabIndex        =   64
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacsB 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           TabIndex        =   63
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacsB 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   390
                           TabIndex        =   62
                           Top             =   0
                           Width           =   280
                        End
                     End
                  End
                  Begin VB.CommandButton CmdLacsBFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLacs.frx":4741
                     Style           =   1  'Graphical
                     TabIndex        =   71
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdLacsBPrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLacs.frx":500B
                     Style           =   1  'Graphical
                     TabIndex        =   72
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdLacsBNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLacs.frx":58D5
                     Style           =   1  'Graphical
                     TabIndex        =   73
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdLacsBLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLacs.frx":619F
                     Style           =   1  'Graphical
                     TabIndex        =   74
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin MSComctlLib.Slider CmdLacsBScroll 
                     Height          =   1335
                     Left            =   450
                     TabIndex        =   75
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
         End
         Begin Threed.SSFrame FraPrincipalParte_A 
            Height          =   3700
            Left            =   -74800
            TabIndex        =   24
            Top             =   400
            Width           =   10700
            _Version        =   65536
            _ExtentX        =   18874
            _ExtentY        =   6526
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
            Begin VB.Frame FraLacsAPrincipal 
               Caption         =   "FraLacsAPrincipal"
               Height          =   3105
               Left            =   120
               TabIndex        =   25
               Top             =   400
               Width           =   10500
               Begin VB.Frame FraLacsA 
                  Caption         =   "FraLacsA"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   26
                  Top             =   150
                  Width           =   10300
                  Begin VB.HScrollBar ScrollLacsA 
                     Height          =   255
                     LargeChange     =   1100
                     Left            =   2700
                     Max             =   6010
                     SmallChange     =   600
                     TabIndex        =   32
                     Top             =   2340
                     Width           =   7400
                  End
                  Begin VB.Frame FraLacsABotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   27
                     Top             =   2300
                     Width           =   1300
                     Begin Threed.SSCommand CmdLacsA 
                        Height          =   300
                        Index           =   0
                        Left            =   0
                        TabIndex        =   28
                        ToolTipText     =   "Incluir/Alterar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContLacs.frx":6A69
                     End
                     Begin Threed.SSCommand CmdLacsA 
                        Height          =   300
                        Index           =   1
                        Left            =   300
                        TabIndex        =   29
                        ToolTipText     =   "Excluir"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContLacs.frx":6D83
                     End
                     Begin Threed.SSCommand CmdLacsA 
                        Height          =   300
                        Index           =   2
                        Left            =   600
                        TabIndex        =   30
                        ToolTipText     =   "Classificar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContLacs.frx":6EDD
                     End
                     Begin Threed.SSCommand CmdLacsA 
                        Height          =   300
                        Index           =   3
                        Left            =   900
                        TabIndex        =   31
                        ToolTipText     =   "Importar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContLacs.frx":7477
                     End
                  End
                  Begin VB.Frame FraLacsABase 
                     Caption         =   "FraLacsABase"
                     Height          =   2100
                     Left            =   680
                     TabIndex        =   33
                     Top             =   120
                     Width           =   9500
                     Begin VB.Frame FraLacsANavega 
                        Caption         =   "FraLacsANavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   34
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridLacsA 
                           Bindings        =   "FrmContLacs.frx":7A11
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   35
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
                           ColumnCount     =   7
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
                              DataField       =   "ContLancamento"
                              Caption         =   "ContLancamento"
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
                                 Format          =   "Dd/MM/YYYY"
                                 HaveTrueFalseNull=   0
                                 FirstDayOfWeek  =   0
                                 FirstWeekOfYear =   0
                                 LCID            =   1046
                                 SubFormatType   =   3
                              EndProperty
                           EndProperty
                           BeginProperty Column03 
                              DataField       =   "Valor"
                              Caption         =   "Valor"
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
                              DataField       =   "AE"
                              Caption         =   "AEPL"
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
                              DataField       =   "Classificacao"
                              Caption         =   "Classificacao"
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
                              DataField       =   "Historico"
                              Caption         =   "Historico"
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
                                 ColumnWidth     =   854,929
                              EndProperty
                              BeginProperty Column01 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1305,071
                              EndProperty
                              BeginProperty Column02 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column03 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1200,189
                              EndProperty
                              BeginProperty Column04 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   494,929
                              EndProperty
                              BeginProperty Column05 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1305,071
                              EndProperty
                              BeginProperty Column06 
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   7994,835
                              EndProperty
                           EndProperty
                        End
                     End
                     Begin VB.Frame FraLacsADados 
                        Caption         =   "                                                                                           FraLacsADados"
                        Height          =   500
                        Left            =   200
                        TabIndex        =   36
                        Top             =   1500
                        Width           =   13300
                        Begin VB.TextBox TxtGridLacsA 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   6
                           Left            =   2070
                           TabIndex        =   43
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacsA 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   5
                           Left            =   1785
                           TabIndex        =   42
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacsA 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   4
                           Left            =   1500
                           TabIndex        =   41
                           ToolTipText     =   "(A)dição  (E)xclusão   (P)Compensação de Prejuízo   (L)ucro"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacsA 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   3
                           Left            =   1215
                           TabIndex        =   40
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacsA 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   2
                           Left            =   930
                           TabIndex        =   39
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacsA 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           TabIndex        =   38
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacsA 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   360
                           TabIndex        =   37
                           Top             =   0
                           Width           =   280
                        End
                     End
                  End
                  Begin VB.CommandButton CmdLacsAFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLacs.frx":7A29
                     Style           =   1  'Graphical
                     TabIndex        =   44
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdLacsAPrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLacs.frx":82F3
                     Style           =   1  'Graphical
                     TabIndex        =   45
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdLacsANext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLacs.frx":8BBD
                     Style           =   1  'Graphical
                     TabIndex        =   46
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdLacsALast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLacs.frx":9487
                     Style           =   1  'Graphical
                     TabIndex        =   47
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin MSComctlLib.Slider CmdLacsAScroll 
                     Height          =   1335
                     Left            =   450
                     TabIndex        =   48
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
         End
         Begin Threed.SSFrame FraPrincipalResumo 
            Height          =   3700
            Left            =   200
            TabIndex        =   23
            Top             =   400
            Width           =   10700
            _Version        =   65536
            _ExtentX        =   18865
            _ExtentY        =   6526
            _StockProps     =   14
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.27
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Begin VB.TextBox TxtLucro 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   2400
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   17
               Top             =   2440
               Width           =   1920
            End
            Begin VB.TextBox TxtLucroreal 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   2400
               MaxLength       =   16
               TabIndex        =   21
               Top             =   3080
               Width           =   1920
            End
            Begin VB.TextBox TxtPreJuizoOper 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   2400
               MaxLength       =   16
               TabIndex        =   19
               Top             =   2760
               Width           =   1920
            End
            Begin VB.TextBox TxtCompensacoes 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   2400
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   15
               Top             =   2120
               Width           =   1920
            End
            Begin VB.TextBox TxtLucroAnterior 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   2400
               MaxLength       =   16
               TabIndex        =   13
               Top             =   1800
               Width           =   1920
            End
            Begin VB.TextBox TxtExclusoes 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   2400
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   11
               Top             =   1480
               Width           =   1920
            End
            Begin VB.TextBox TxtAdicoes 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   2400
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   9
               Top             =   1160
               Width           =   1920
            End
            Begin VB.TextBox TxtLucroLiquido 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   2400
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   7
               Top             =   840
               Width           =   1920
            End
            Begin VB.TextBox TxtData 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   7540
               MaxLength       =   10
               TabIndex        =   5
               Top             =   200
               Width           =   1200
            End
            Begin VB.TextBox TxtEmpresa 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2400
               Locked          =   -1  'True
               MaxLength       =   2
               TabIndex        =   132
               Top             =   520
               Width           =   420
            End
            Begin VB.TextBox TxtRegistro 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2400
               MaxLength       =   10
               TabIndex        =   3
               Top             =   200
               Width           =   1200
            End
            Begin Threed.SSCommand CmdLucroAnterior 
               Height          =   300
               Left            =   4570
               TabIndex        =   135
               ToolTipText     =   "Buscar Lucro ou Prejuizo Anterior"
               Top             =   1800
               Width           =   300
               _Version        =   65536
               _ExtentX        =   529
               _ExtentY        =   529
               _StockProps     =   78
               BevelWidth      =   1
               AutoSize        =   1
               Picture         =   "FrmContLacs.frx":9D51
            End
            Begin Threed.SSCommand CmdPrejuizoOper 
               Height          =   300
               Left            =   4570
               TabIndex        =   136
               ToolTipText     =   "Buscar Lucro ou Prejuizo Anterior"
               Top             =   2760
               Width           =   300
               _Version        =   65536
               _ExtentX        =   529
               _ExtentY        =   529
               _StockProps     =   78
               BevelWidth      =   1
               AutoSize        =   1
               Picture         =   "FrmContLacs.frx":A2EB
            End
            Begin Threed.SSCommand CmdLucroReal 
               Height          =   300
               Left            =   4570
               TabIndex        =   137
               Top             =   3080
               Width           =   300
               _Version        =   65536
               _ExtentX        =   529
               _ExtentY        =   529
               _StockProps     =   78
               BevelWidth      =   1
               AutoSize        =   1
               Picture         =   "FrmContLacs.frx":A885
            End
            Begin Threed.SSCommand CmdLucroLiquido 
               Height          =   300
               Left            =   4570
               TabIndex        =   134
               ToolTipText     =   "Calcular Lucro Liquido"
               Top             =   840
               Width           =   300
               _Version        =   65536
               _ExtentX        =   529
               _ExtentY        =   529
               _StockProps     =   78
               BevelWidth      =   1
               AutoSize        =   1
               Picture         =   "FrmContLacs.frx":AE1F
            End
            Begin VB.Label LblLucro 
               AutoSize        =   -1  'True
               Caption         =   "&Lucro:"
               Height          =   210
               Left            =   195
               TabIndex        =   16
               Top             =   2440
               Width           =   465
            End
            Begin VB.Image Image1 
               BorderStyle     =   1  'Fixed Single
               Height          =   1755
               Left            =   6900
               Picture         =   "FrmContLacs.frx":B3B9
               Stretch         =   -1  'True
               Top             =   1620
               Width           =   1845
            End
            Begin VB.Label LblLucroreal 
               AutoSize        =   -1  'True
               Caption         =   "&Lucro Real :"
               Height          =   210
               Left            =   200
               TabIndex        =   20
               Top             =   3080
               Width           =   870
            End
            Begin VB.Label LblPreJuizOOper 
               AutoSize        =   -1  'True
               Caption         =   "&Base Calc Negativa Anterior :"
               Height          =   210
               Left            =   195
               TabIndex        =   18
               Top             =   2760
               Width           =   2130
            End
            Begin VB.Label LblCompensacoes 
               AutoSize        =   -1  'True
               Caption         =   "&Compensações Prejuizo:"
               Height          =   210
               Left            =   195
               TabIndex        =   14
               Top             =   2115
               Width           =   1785
            End
            Begin VB.Label LblLucroAnterior 
               AutoSize        =   -1  'True
               Caption         =   "&Lucro Anterior :"
               Height          =   210
               Left            =   200
               TabIndex        =   12
               Top             =   1800
               Width           =   1140
            End
            Begin VB.Label LblExclusoes 
               AutoSize        =   -1  'True
               Caption         =   "&Exclusões :"
               Height          =   210
               Left            =   200
               TabIndex        =   10
               Top             =   1480
               Width           =   840
            End
            Begin VB.Label LblAdicoes 
               AutoSize        =   -1  'True
               Caption         =   "&Adições :"
               Height          =   210
               Left            =   200
               TabIndex        =   8
               Top             =   1160
               Width           =   690
            End
            Begin VB.Label LblLucroLiquido 
               AutoSize        =   -1  'True
               Caption         =   "&Lucro Líquido antes do IR :"
               Height          =   210
               Left            =   195
               TabIndex        =   6
               Top             =   840
               Width           =   1920
            End
            Begin VB.Label LblData 
               AutoSize        =   -1  'True
               Caption         =   "&Data :"
               Height          =   210
               Left            =   6370
               TabIndex        =   4
               Top             =   200
               Width           =   420
            End
            Begin VB.Label LblEmpresaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2845
               TabIndex        =   133
               Top             =   520
               Width           =   5895
            End
            Begin VB.Label LblEmpresa 
               AutoSize        =   -1  'True
               Caption         =   "&Empresa :"
               Height          =   210
               Left            =   200
               TabIndex        =   131
               Top             =   520
               Width           =   720
            End
            Begin VB.Label LblRegistro 
               AutoSize        =   -1  'True
               Caption         =   "&Registro :"
               Height          =   210
               Left            =   200
               TabIndex        =   2
               Top             =   200
               Width           =   690
            End
         End
         Begin Threed.SSFrame FraPrincipalIR 
            Height          =   3700
            Left            =   -74800
            TabIndex        =   100
            Top             =   400
            Width           =   10700
            _Version        =   65536
            _ExtentX        =   18874
            _ExtentY        =   6526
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
            Begin VB.Frame FraIRPrincipal 
               Caption         =   "FraIRPrincipal"
               Height          =   3105
               Left            =   120
               TabIndex        =   101
               Top             =   400
               Width           =   10500
               Begin VB.Frame FraIR 
                  Caption         =   "FraIR"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   102
                  Top             =   150
                  Width           =   10300
                  Begin VB.CommandButton CmdIRLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLacs.frx":CF23
                     Style           =   1  'Graphical
                     TabIndex        =   119
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdIRNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLacs.frx":D7ED
                     Style           =   1  'Graphical
                     TabIndex        =   118
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdIRPrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLacs.frx":E0B7
                     Style           =   1  'Graphical
                     TabIndex        =   117
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdIRFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLacs.frx":E981
                     Style           =   1  'Graphical
                     TabIndex        =   116
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.Frame FraIRBase 
                     Caption         =   "FraIRBase"
                     Height          =   2100
                     Left            =   680
                     TabIndex        =   109
                     Top             =   120
                     Width           =   9500
                     Begin VB.Frame FraIRDados 
                        Caption         =   "                                                                                           FraIRDados"
                        Height          =   500
                        Left            =   200
                        TabIndex        =   112
                        Top             =   1500
                        Width           =   13300
                        Begin VB.TextBox TxtGridIR 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   360
                           TabIndex        =   113
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridIR 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           Locked          =   -1  'True
                           TabIndex        =   114
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridIR 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   2
                           Left            =   930
                           TabIndex        =   115
                           Top             =   0
                           Width           =   280
                        End
                     End
                     Begin VB.Frame FraIRNavega 
                        Caption         =   "FraIRNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   110
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridIR 
                           Bindings        =   "FrmContLacs.frx":F24B
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   111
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
                           BeginProperty Column02 
                              DataField       =   "Valor"
                              Caption         =   "Valor"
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
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column01 
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   4500,284
                              EndProperty
                              BeginProperty Column02 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1604,976
                              EndProperty
                           EndProperty
                        End
                     End
                  End
                  Begin VB.Frame FraIRBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   103
                     Top             =   2300
                     Width           =   1300
                     Begin Threed.SSCommand CmdIR 
                        Height          =   300
                        Index           =   0
                        Left            =   0
                        TabIndex        =   104
                        ToolTipText     =   "Incluir/Alterar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContLacs.frx":F263
                     End
                     Begin Threed.SSCommand CmdIR 
                        Height          =   300
                        Index           =   1
                        Left            =   300
                        TabIndex        =   105
                        ToolTipText     =   "Excluir"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContLacs.frx":F57D
                     End
                     Begin Threed.SSCommand CmdIR 
                        Height          =   300
                        Index           =   2
                        Left            =   600
                        TabIndex        =   106
                        ToolTipText     =   "Classificar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContLacs.frx":F6D7
                     End
                     Begin Threed.SSCommand CmdIR 
                        Height          =   300
                        Index           =   3
                        Left            =   900
                        TabIndex        =   107
                        ToolTipText     =   "Calcular Automaticamente"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContLacs.frx":FC71
                     End
                  End
                  Begin VB.HScrollBar ScrollIR 
                     Height          =   255
                     LargeChange     =   1100
                     Left            =   2700
                     Max             =   6010
                     SmallChange     =   600
                     TabIndex        =   108
                     Top             =   2340
                     Width           =   7400
                  End
                  Begin MSComctlLib.Slider CmdIRScroll 
                     Height          =   1335
                     Left            =   450
                     TabIndex        =   120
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
         End
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   22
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
         TabIndex        =   53
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContLacs.frx":1020B
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   78
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContLacs.frx":1095D
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   121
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
         TabIndex        =   122
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContLacs.frx":110AF
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   123
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContLacs.frx":11801
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   124
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmContLacs.frx":11F53
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   315
         Left            =   5535
         TabIndex        =   125
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   7360
         TabIndex        =   126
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
         WindowShowGroupTree=   -1  'True
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   90
         Top             =   5370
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
               Picture         =   "FrmContLacs.frx":124ED
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLacs.frx":12809
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLacs.frx":12B25
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLacs.frx":12E41
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLacs.frx":1371D
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLacs.frx":13A39
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLacs.frx":13E8D
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLacs.frx":142E1
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLacs.frx":145FD
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   128
         ToolTipText     =   "Efetivar"
         Top             =   4470
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmContLacs.frx":14917
      End
      Begin Threed.SSCommand CmdImpOK 
         Height          =   540
         Left            =   150
         TabIndex        =   130
         ToolTipText     =   "Imprimir o Lacs"
         Top             =   4470
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmContLacs.frx":151F1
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
         Left            =   150
         TabIndex        =   129
         Top             =   4770
         Width           =   11040
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   127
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
Attribute VB_Name = "FrmContLacs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Apuracao As String
Dim Opcao As String
Dim TblContLacs As Recordset
Dim TblContLacsAux As Recordset
Dim Registro As String
Dim TabelaCriada As String
Dim CalculoOk As Boolean
'***********************************************************
Dim Resultado As String
Dim Csll As String
Dim Irpj As String
'******************* LacsA ********************************
Dim ColunaLacsASel As String
Dim WithEvents TblGridContLacsA As Recordset
Attribute TblGridContLacsA.VB_VarHelpID = -1
'******************* LacsB ********************************
Dim ColunaLacsBSel As String
Dim WithEvents TblGridContLacsB As Recordset
Attribute TblGridContLacsB.VB_VarHelpID = -1
Dim Ant As Double
'******************* LacsProcesso *************************
Dim ColunaLacsProcessoSel As String
Dim WithEvents TblGridContLacsProcesso As Recordset
Attribute TblGridContLacsProcesso.VB_VarHelpID = -1
'******************* IR ************************************
Dim ColunaIRSel As String
Dim WithEvents TblGridContLacsIR As Recordset
Attribute TblGridContLacsIR.VB_VarHelpID = -1
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    '********************************************* LacsA ***********************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "ContLacsATmp"
    IndiceTmp = "Registro, Sequencia"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* LacsA ***********************************************************************
    '****************************************************************************************************************************
    Set TblGridContLacsA = New Recordset
    '****************************************************************************************************************************
    '********************************************* LacsB ***********************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "ContLacsBTmp"
    IndiceTmp = "Registro, Sequencia"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* LacsB ***********************************************************************
    '****************************************************************************************************************************
    Set TblGridContLacsB = New Recordset
    '****************************************************************************************************************************
    '********************************************* LacsPROCESSO ****************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "ContLacsProcessoTmp"
    IndiceTmp = "Registro, Sequencia"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* LacsPROCESSO ****************************************************************
    '****************************************************************************************************************************
    Set TblGridContLacsProcesso = New Recordset
    '*****************************************************************************************************************************
    '********************************************** IR ***************************************************************************
    '*****************************************************************************************************************************
    TabelaTmp = "ContLacsIRTmp"
    IndiceTmp = "Registro, Codigo"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
       MsgBox "Tabela não criada.", vbCritical, TabelaTmp
    End
    End If
    '********************************************************************************************************************************
    '************************************************* IR ***************************************************************************
    '********************************************************************************************************************************
    Set TblGridContLacsIR = New Recordset
    '********************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    PosicionarGrid
    Me.Show
    Ativa_Botao
    '****************************************************************************************************************************
    SQL = " SELECT Apuracao FROM ContLalurCfg" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Apuracao = TblCons("Apuracao")
    Else
        Apuracao = 0
    End If
    Set TblCons = Nothing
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
    '****************************************************************************************************************************
    '                    HELP
    '****************************************************************************************************************************
    Arq = "F:\Integrado\Help\" + Mid(Me.Name, 4) + ".Pdf"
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
    OptEmpresa.Visible = False
    OptRegistro.Value = False
    OptEmpresa.Value = False
    Limpa_Campos
    Desativa_Campos
    '****************************************************************************************************************************
    TlbOpcoes.Buttons(7).Visible = False
    '****************************************************************************************************************************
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
    TxtEmpresa.Enabled = True
    TxtData.Enabled = True
    TxtLucroLiquido.Enabled = True
    TxtAdicoes.Enabled = True
    TxtExclusoes.Enabled = True
    TxtLucroAnterior.Enabled = True
    TxtCompensacoes.Enabled = True
    TxtLucro.Enabled = True
    TxtPreJuizoOper.Enabled = True
    TxtLucroreal.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtData.Enabled = False
    TxtLucroLiquido.Enabled = False
    TxtAdicoes.Enabled = False
    TxtExclusoes.Enabled = False
    TxtLucroAnterior.Enabled = False
    TxtCompensacoes.Enabled = False
    TxtLucro.Enabled = False
    TxtPreJuizoOper.Enabled = False
    TxtLucroreal.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblContLacs.EOF Or TblContLacs.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM ContLacs WHERE Registro = " + MSqlStr(TblContLacs("Registro"))
    Set TblContLacsAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblContLacsAux("Registro"))) Then TxtRegistro = Trim(TblContLacsAux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblContLacsAux("Empresa"))) Then TxtEmpresa = Trim(TblContLacsAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblContLacsAux("Data"))) Then TxtData = Trim(TblContLacsAux("Data")) Else TxtData = ""
    If Not (IsNull(TblContLacsAux("LucroLiquido"))) Then TxtLucroLiquido = MFormat(TblContLacsAux("LucroLiquido"), "999999999999#,##")
    If Not (IsNull(TblContLacsAux("Adicoes"))) Then TxtAdicoes = MFormat(TblContLacsAux("Adicoes"), "999999999999#,##")
    If Not (IsNull(TblContLacsAux("Exclusoes"))) Then TxtExclusoes = MFormat(TblContLacsAux("Exclusoes"), "999999999999#,##")
    If Not (IsNull(TblContLacsAux("LucroAnterior"))) Then TxtLucroAnterior = MFormat(TblContLacsAux("LucroAnterior"), "999999999999#,##")
    If Not (IsNull(TblContLacsAux("Compensacoes"))) Then TxtCompensacoes = MFormat(TblContLacsAux("Compensacoes"), "999999999999#,##")
    If Not (IsNull(TblContLacsAux("Lucro"))) Then TxtLucro = MFormat(TblContLacsAux("Lucro"), "999999999999#,##")
    If Not (IsNull(TblContLacsAux("PreJuizOOper"))) Then TxtPreJuizoOper = MFormat(TblContLacsAux("PreJuizOOper"), "999999999999#,##")
    If Not (IsNull(TblContLacsAux("Lucroreal"))) Then TxtLucroreal = MFormat(TblContLacsAux("Lucroreal"), "999999999999#,##")
    DescricaoEmpresa
    Registro = TxtRegistro
    DispLblNavegacao
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DisplayLacsA
    '****************************************************************************************************************************
    DisplayLacsB
    '****************************************************************************************************************************
    DisplayLacsProcesso
    '****************************************************************************************************************************
    DisplayIR
    '****************************************************************************************************************************
    Calcular
End Sub
Private Sub DispLblNavegacao()
    If TxtRegistro <> "" Then
        LblNavegacao = TxtRegistro + " " + TxtData
        LblNavegacao.Visible = True
    End If
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtRegistro.Text Then Exit Sub
    TabelaCriada = TxtRegistro.Text
'******************* LacsA ********************************
    SQL = "DELETE ContLacsATmp"
    AbreTabela.SqlSELECT (SQL)
'***********************************************************
    SQL = "INSERT INTO ContLacsATmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContLacsA " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro.Text)
    AbreTabela.SqlSELECT (SQL)
'***********************************************************
    SQL = " UPDATE ContLacsATmp SET " + Chr(13)
    SQL = SQL + " ContLancamento = '0000000000'" + Chr(13)
    SQL = SQL + " WHERE ContLancamento IS NULL"
    AbreTabela.SqlSELECT (SQL)
'******************* LacsB ********************************
    SQL = "DELETE ContLacsBTmp"
    AbreTabela.SqlSELECT (SQL)
'***********************************************************
    SQL = "INSERT INTO ContLacsBTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContLacsB " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro.Text)
    AbreTabela.SqlSELECT (SQL)
'***********************************************************
    SQL = " UPDATE ContLacsBTmp SET " + Chr(13)
    SQL = SQL + " ContLancamento = '0000000000'" + Chr(13)
    SQL = SQL + " WHERE ContLancamento IS NULL"
    AbreTabela.SqlSELECT (SQL)
'******************* LacsProcesso *************************
    SQL = "DELETE ContLacsProcessoTmp"
    AbreTabela.SqlSELECT (SQL)
'***********************************************************
    SQL = "INSERT INTO ContLacsProcessoTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContLacsProcesso " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro.Text)
    AbreTabela.SqlSELECT (SQL)
'***********************************************************
    If Opcao = "I" Or Opcao = "A" Then
       FraLacsADados.Enabled = True
       FraLacsBDados.Enabled = True
       FraLacsProcessoDados.Enabled = True
    Else
       FraLacsADados.Enabled = False
       FraLacsBDados.Enabled = Fals
       FraLacsProcessoDados.Enabled = False
    End If
'******************* IR ************************************
    SQL = "DELETE ContLacsIRTmp"
    AbreTabela.SqlSELECT (SQL)
'***********************************************************
    SQL = "INSERT INTO ContLacsIRTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContLacsIR " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro.Text)
    AbreTabela.SqlSELECT (SQL)
'***********************************************************
    If Opcao = "I" Or Opcao = "A" Then
       FraLacsADados.Enabled = True
       FraLacsBDados.Enabled = True
       FraLacsProcessoDados.Enabled = True
       FraIrDados.Enabled = True
    Else
       FraLacsADados.Enabled = False
       FraLacsBDados.Enabled = Fals
       FraLacsProcessoDados.Enabled = False
       FraIrDados.Enabled = False
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtRegistro = "" Then Exit Sub
    Calcular
    For A = 0 To 6
        TxtGridLacsA(A) = ""
    Next A
    For A = 0 To 8
        TxtGridLacsB(A) = ""
    Next A
    For A = 0 To 4
        TxtGridLacsProcesso(A) = ""
    Next A
    For A = 0 To 2
        TxtGridIr(A) = ""
    Next A
    Botao_Gravar
End Sub
'********************************************************************************************************************************
Private Sub CmdImpOK_Click()
    If TxtRegistro = "" Then Exit Sub
    Dim Lin As Double
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContLacsDatRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContLacsDatRel (" + Chr(13)
    SQL = SQL + " Empresa        VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " Inicio         Date ," + Chr(13)
    SQL = SQL + " Termino        Date )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Apuracao = "M" Then DatMin = MDataPri(TxtData): DatMax = MDataUlt(TxtData)
    If Apuracao = "T" And Format(TxtData, "MM") >= "01" And Format(TxtData, "MM") <= "03" Then DatMin = "01/01/" + Format(TxtData, "YYYY"): DatMax = "31/03/" + Format(TxtData, "YYYY")
    If Apuracao = "T" And Format(TxtData, "MM") >= "04" And Format(TxtData, "MM") <= "06" Then DatMin = "01/04/" + Format(TxtData, "YYYY"): DatMax = "30/06/" + Format(TxtData, "YYYY")
    If Apuracao = "T" And Format(TxtData, "MM") >= "07" And Format(TxtData, "MM") <= "09" Then DatMin = "01/07/" + Format(TxtData, "YYYY"): DatMax = "30/09/" + Format(TxtData, "YYYY")
    If Apuracao = "T" And Format(TxtData, "MM") >= "10" And Format(TxtData, "MM") <= "12" Then DatMin = "01/10/" + Format(TxtData, "YYYY"): DatMax = "31/12/" + Format(TxtData, "YYYY")
    If Apuracao = "A" Then DatMin = "01/01/" + Format(TxtData, "YYYY"): DatMax = "31/12/" + Format(TxtData, "YYYY")
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContLacsDatRel (" + Chr(13)
    SQL = SQL + " Empresa ," + Chr(13)
    SQL = SQL + " Inicio  ," + Chr(13)
    SQL = SQL + " Termino )" + Chr(13)
    SQL = SQL + " VALUES  (" + Chr(13)
    SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
    SQL = SQL + MSqlDat(DatMin) + ", " + Chr(13)
    SQL = SQL + MSqlDat(DatMax) + ") "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContLacsRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContLacsRel AS" + Chr(13)
    SQL = SQL + " SELECT * FROM  ContLacs WHERE Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContLacsARel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContLacsARel (" + Chr(13)
    SQL = SQL + " Registro       VARCHAR2(10)  ," + Chr(13)
    SQL = SQL + " Sequencia      VARCHAR2(5)  ," + Chr(13)
    SQL = SQL + " Empresa        VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " Classificacao  VARCHAR2(13)  ," + Chr(13)
    SQL = SQL + " Data           DATE ," + Chr(13)
    SQL = SQL + " Historico      VARCHAR2(512) ," + Chr(13)
    SQL = SQL + " Adicao         NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " Exclusao       NUMBER(16,4) )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContLacsARel (" + Chr(13)
    SQL = SQL + " Registro    ," + Chr(13)
    SQL = SQL + " Sequencia   ," + Chr(13)
    SQL = SQL + " Empresa     ," + Chr(13)
    SQL = SQL + " Classificacao       ," + Chr(13)
    SQL = SQL + " Data        ," + Chr(13)
    SQL = SQL + " Historico   ," + Chr(13)
    SQL = SQL + " Adicao      ," + Chr(13)
    SQL = SQL + " Exclusao    )" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
    SQL = SQL + " Sequencia   ," + Chr(13)
    SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
    SQL = SQL + " Classificacao       ," + Chr(13)
    SQL = SQL + MSqlDat(TxtData) + ", " + Chr(13)
    SQL = SQL + " Historico   ," + Chr(13)
    SQL = SQL + " DECODE(AE,'A',ABS(Valor),0)" + ", " + Chr(13)
    SQL = SQL + " DECODE(AE,'E',ABS(Valor),0)" + "  " + Chr(13)
    SQL = SQL + " FROM ContLacsATmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContLacsDemRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContLacsDemRel (" + Chr(13)
    SQL = SQL + " Registro       VARCHAR2(10)  ," + Chr(13)
    SQL = SQL + " Sequencia      VARCHAR2(3)   ," + Chr(13)
    SQL = SQL + " Empresa        VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " Titulo         VARCHAR2(100) ," + Chr(13)
    SQL = SQL + " Data           DATE          ," + Chr(13)
    SQL = SQL + " Historico      VARCHAR2(512) ," + Chr(13)
    SQL = SQL + " Adicao         NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Exclusao       NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Saldo          NUMBER(16,4)  )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '*****************************************VALOR DO LUCRO LIQUIDO*************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT NVL(0 - Debito + Credito,0) AS VrResultado FROM ContPlanoSaldo " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND MesAno = " + MSqlStr(Format(DatMax, "MMYY")) + Chr(13)
    SQL = SQL + " AND Classificacao=" + MSqlStr(Resultado)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VrResultado = TblCons("VrResultado")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(Total) AS VrCsll" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT SUM(-Valor) AS Total FROM ContLancamento " + Chr(13)
    SQL = SQL + "       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND Data " + MSqlDatBt(DatMin, DatMax) + Chr(13)
    SQL = SQL + "       AND Debite = " + MSqlStr(Right(Csll, 7)) + Chr(13)
    SQL = SQL + "       AND Lote <> " + MSqlStr("999999") + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       SELECT SUM(Valor) AS Total FROM ContLancamento " + Chr(13)
    SQL = SQL + "       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND Data " + MSqlDatBt(DatMin, DatMax) + Chr(13)
    SQL = SQL + "       AND Credite = " + MSqlStr(Right(Csll, 7)) + Chr(13)
    SQL = SQL + "       AND Lote <> " + MSqlStr("999999") + Chr(13)
    SQL = SQL + "      )"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        VrCsll = MVal(TblCons("VrCsll"))
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
        SQL = " SELECT SUM(Total) AS VrIrpj" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT SUM(-Valor) AS Total FROM ContLancamento " + Chr(13)
    SQL = SQL + "       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND Data " + MSqlDatBt(DatMin, DatMax) + Chr(13)
    SQL = SQL + "       AND Debite = " + MSqlStr(Right(Irpj, 7)) + Chr(13)
    SQL = SQL + "       AND Lote <> " + MSqlStr("999999") + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       SELECT SUM(Valor) AS Total FROM ContLancamento " + Chr(13)
    SQL = SQL + "       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND Data " + MSqlDatBt(DatMin, DatMax) + Chr(13)
    SQL = SQL + "       AND Credite = " + MSqlStr(Right(Irpj, 7)) + Chr(13)
    SQL = SQL + "       AND Lote <> " + MSqlStr("999999") + Chr(13)
    SQL = SQL + "      )"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        VrIrpj = MVal(TblCons("VrIrpj"))
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LucroLiquido = PFormat(VrResultado - VrCsll - VrIrpj, "999999999999#,##")
    '****************************************************************************************************************************
    Seq = 0
    Saldo = 0
    '****************************************************************************************************************************
    Saldo = Saldo + LucroLiquido
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContLacsDemRel (" + Chr(13)
    SQL = SQL + " Registro   ," + Chr(13)
    SQL = SQL + " Sequencia  ," + Chr(13)
    SQL = SQL + " Empresa    ," + Chr(13)
    SQL = SQL + " Titulo     ," + Chr(13)
    SQL = SQL + " Data       ," + Chr(13)
    SQL = SQL + " Historico  ," + Chr(13)
    SQL = SQL + " Adicao     ," + Chr(13)
    SQL = SQL + " Exclusao   ," + Chr(13)
    SQL = SQL + " Saldo      )" + Chr(13)
    SQL = SQL + " VALUES     (" + Chr(13)
    SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
    SQL = SQL + MSqlStr(PFormat(Seq, "###")) + ", " + Chr(13)
    SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
    SQL = SQL + MSqlStr("0-RESULTADO DO PERÍODO") + ", " + Chr(13)
    SQL = SQL + MSqlDat(TxtData) + ", " + Chr(13)
    SQL = SQL + MSqlStr("RESULTADO DO PERÍODO") + ", " + Chr(13)
    SQL = SQL + MSqlNum(0) + ", " + Chr(13)
    SQL = SQL + MSqlNum(0) + ", " + Chr(13)
    SQL = SQL + MSqlNum(Saldo) + ") "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '*****************************************VALOR DAS ADIÇÕES *****************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT P.Descricao||' '||A.Classificacao AS Historico," + Chr(13)
    SQL = SQL + " SUM(Adicao) AS Valor" + Chr(13)
    SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_ContLacsARel A," + Chr(13)
    SQL = SQL + "       ContPlano P" + Chr(13)
    SQL = SQL + " WHERE A.Empresa = P.Empresa" + Chr(13)
    SQL = SQL + " AND   A.Classificacao = P.Classificacao" + Chr(13)
    SQL = SQL + " GROUP BY P.Descricao||' '||A.Classificacao" + Chr(13)
    SQL = SQL + " ORDER BY P.Descricao||' '||A.Classificacao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            '********************************************************************************************************************
            Seq = Seq + 1
            Saldo = Saldo + TblCons("Valor")
            '********************************************************************************************************************
            If TblCons("Valor") <> 0 Then
                SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContLacsDemRel (" + Chr(13)
                SQL = SQL + " Registro   ," + Chr(13)
                SQL = SQL + " Sequencia  ," + Chr(13)
                SQL = SQL + " Empresa    ," + Chr(13)
                SQL = SQL + " Titulo     ," + Chr(13)
                SQL = SQL + " Data       ," + Chr(13)
                SQL = SQL + " Historico  ," + Chr(13)
                SQL = SQL + " Adicao     ," + Chr(13)
                SQL = SQL + " Exclusao   ," + Chr(13)
                SQL = SQL + " Saldo      )" + Chr(13)
                SQL = SQL + " VALUES     (" + Chr(13)
                SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
                SQL = SQL + MSqlStr(PFormat(Seq, "###")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
                SQL = SQL + MSqlStr("1-ADIÇÕES") + ", " + Chr(13)
                SQL = SQL + MSqlDat(TxtData) + ", " + Chr(13)
                SQL = SQL + MSqlStr(TblCons("Historico")) + ", " + Chr(13)
                SQL = SQL + MSqlNum(TblCons("Valor")) + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                SQL = SQL + MSqlNum(Saldo) + ") "
                AbreTabela.SqlSELECT (SQL)
            End If
            '********************************************************************************************************************
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '*****************************************VALOR DAS EXCLUSÔES****************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT P.Descricao||' '||A.Classificacao AS Historico," + Chr(13)
    SQL = SQL + " SUM(Exclusao) AS Valor" + Chr(13)
    SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_ContLacsARel A," + Chr(13)
    SQL = SQL + "       ContPlano P" + Chr(13)
    SQL = SQL + " WHERE A.Empresa = P.Empresa" + Chr(13)
    SQL = SQL + " AND   A.Classificacao = P.Classificacao" + Chr(13)
    SQL = SQL + " GROUP BY P.Descricao||' '||A.Classificacao" + Chr(13)
    SQL = SQL + " ORDER BY P.Descricao||' '||A.Classificacao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            '********************************************************************************************************************
            Seq = Seq + 1
            Saldo = Saldo - TblCons("Valor")
            '********************************************************************************************************************
            If TblCons("Valor") <> 0 Then
                SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContLacsDemRel (" + Chr(13)
                SQL = SQL + " Registro   ," + Chr(13)
                SQL = SQL + " Sequencia  ," + Chr(13)
                SQL = SQL + " Empresa    ," + Chr(13)
                SQL = SQL + " Titulo     ," + Chr(13)
                SQL = SQL + " Data       ," + Chr(13)
                SQL = SQL + " Historico  ," + Chr(13)
                SQL = SQL + " Adicao     ," + Chr(13)
                SQL = SQL + " Exclusao   ," + Chr(13)
                SQL = SQL + " Saldo      )" + Chr(13)
                SQL = SQL + " VALUES     (" + Chr(13)
                SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
                SQL = SQL + MSqlStr(PFormat(Seq, "###")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
                SQL = SQL + MSqlStr("2-EXCLUSÕES") + ", " + Chr(13)
                SQL = SQL + MSqlDat(TxtData) + ", " + Chr(13)
                SQL = SQL + MSqlStr(TblCons("Historico")) + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                SQL = SQL + MSqlNum(TblCons("Valor")) + ", " + Chr(13)
                SQL = SQL + MSqlNum(Saldo) + ") "
                AbreTabela.SqlSELECT (SQL)
            End If
            '********************************************************************************************************************
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Seq = 0
    '****************************************************************************************************************************
    SQL = " SELECT Anterior" + Chr(13)
    SQL = SQL + " FROM   ContLacsBTmp" + Chr(13)
    SQL = SQL + " WHERE  Sequencia  IN (SELECT MIN(Sequencia) FROM ContLacsBTmp)" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       Anterior = TblCons("Anterior")
    Else
       Anterior = 0
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContLacsBRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContLacsBRel (" + Chr(13)
    SQL = SQL + " Registro       VARCHAR2(10) ," + Chr(13)
    SQL = SQL + " Sequencia      VARCHAR2(3)  ," + Chr(13)
    SQL = SQL + " Empresa        VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " Classificacao  VARCHAR2(13) ," + Chr(13)
    SQL = SQL + " Data           DATE         ," + Chr(13)
    SQL = SQL + " Historico      VARCHAR2(512)," + Chr(13)
    SQL = SQL + " Anterior       NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " Debito         NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " Credito        NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " Atual          NUMBER(16,4) )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT B.Data," + Chr(13)
    SQL = SQL + "        P.Descricao," + Chr(13)
    SQL = SQL + "        B.Classificacao," + Chr(13)
    SQL = SQL + "        SUM(B.Debito) AS Debito," + Chr(13)
    SQL = SQL + "        SUM(B.Credito) AS Credito" + Chr(13)
    SQL = SQL + " FROM   ContLacs L," + Chr(13)
    SQL = SQL + "        ContLacsB B," + Chr(13)
    SQL = SQL + "        ContPlano P" + Chr(13)
    SQL = SQL + " WHERE  L.Registro = B.Registro" + Chr(13)
    SQL = SQL + " AND    B.Classificacao = P.Classificacao" + Chr(13)
    SQL = SQL + " AND    L.Empresa = P.Empresa" + Chr(13)
    SQL = SQL + " GROUP BY B.Data," + Chr(13)
    SQL = SQL + "          B.Classificacao," + Chr(13)
    SQL = SQL + "          P.Descricao" + Chr(13)
    SQL = SQL + " ORDER BY B.Data," + Chr(13)
    SQL = SQL + "          B.Classificacao," + Chr(13)
    SQL = SQL + "          P.Descricao" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            '********************************************************************************************************************
            Seq = Seq + 1
            Atual = Anterior - TblCons("Debito") + TblCons("Credito")
            '********************************************************************************************************************
            SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContLacsBRel (" + Chr(13)
            SQL = SQL + " Registro    ," + Chr(13)
            SQL = SQL + " Sequencia   ," + Chr(13)
            SQL = SQL + " Empresa     ," + Chr(13)
            SQL = SQL + " Classificacao ," + Chr(13)
            SQL = SQL + " Data        ," + Chr(13)
            SQL = SQL + " Historico   ," + Chr(13)
            SQL = SQL + " Anterior    ," + Chr(13)
            SQL = SQL + " Debito      ," + Chr(13)
            SQL = SQL + " Credito     ," + Chr(13)
            SQL = SQL + " Atual       )" + Chr(13)
            SQL = SQL + " VALUES     (" + Chr(13)
            SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
            SQL = SQL + MSqlStr(PFormat(Seq, "###")) + ", " + Chr(13)
            SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
            SQL = SQL + MSqlStr(TblCons("Classificacao")) + ", " + Chr(13)
            SQL = SQL + MSqlDat(TblCons("Data")) + ", " + Chr(13)
            SQL = SQL + MSqlStr(TblCons("Descricao")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(Anterior) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblCons("Debito")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblCons("Credito")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(Atual) + ") "
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            Anterior = Atual
            '********************************************************************************************************************
            TblCons.MoveNext
         Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "ContLacs.Rpt"
    Imprimir.WindowTitle = "Livro de Apuração do Lucro Real"
    Imprimir.Action = 1
    Screen.MousePointer = 0
End Sub
'********************************************************************************************************************************
Private Sub Calcular()
    '****************************************************************************************************************************
    If Apuracao = "M" Then DatMin = MDataPri(TxtData): DatMax = MDataUlt(TxtData)
    If Apuracao = "T" And Format(TxtData, "MM") >= "01" And Format(TxtData, "MM") <= "03" Then DatMin = "01/01/" + Format(TxtData, "YYYY"): DatMax = "31/03/" + Format(TxtData, "YYYY")
    If Apuracao = "T" And Format(TxtData, "MM") >= "04" And Format(TxtData, "MM") <= "06" Then DatMin = "01/04/" + Format(TxtData, "YYYY"): DatMax = "30/06/" + Format(TxtData, "YYYY")
    If Apuracao = "T" And Format(TxtData, "MM") >= "07" And Format(TxtData, "MM") <= "09" Then DatMin = "01/07/" + Format(TxtData, "YYYY"): DatMax = "30/09/" + Format(TxtData, "YYYY")
    If Apuracao = "T" And Format(TxtData, "MM") >= "10" And Format(TxtData, "MM") <= "12" Then DatMin = "01/10/" + Format(TxtData, "YYYY"): DatMax = "31/12/" + Format(TxtData, "YYYY")
    If Apuracao = "A" Then DatMin = "01/01/" + Format(TxtData, "YYYY"): DatMax = "31/12/" + Format(TxtData, "YYYY")
    '****************************************************************************************************************************
    SQL = " SELECT NVL(0 - Debito + Credito,0) AS VrResultado FROM ContPlanoSaldo " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND MesAno = " + MSqlStr(Format(DatMax, "MMYY")) + Chr(13)
    SQL = SQL + " AND Classificacao=" + MSqlStr(Resultado)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        VrResultado = MVal(TblCons("VrResultado"))
    End If
    Set TblCons = Nothing
    '*************************************************************************************************************************
    SQL = " SELECT SUM(VALOR)" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT SUM(-VALOR) AS VALOR FROM contlancamento" + Chr(13)
    SQL = SQL + "       WHERE Lote = '999999'" + Chr(13)
    SQL = SQL + "       AND  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND  Data " + MSqlDatBt(MDataPri(DatMax), MDataUlt(DatMax)) + Chr(13)
    SQL = SQL + "       AND  Debite = " + MSqlStr(Right(Resultado, 7)) + Chr(13)
    
    SQL = SQL + "       AND  Credite NOT IN (SELECT Redutor FROM ContPlano WHERE SUBSTR(Classificacao , 1,1) IN ('8','9') AND  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
    
    
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       SELECT SUM(VALOR) AS VALOR  FROM contlancamento" + Chr(13)
    SQL = SQL + "       WHERE Lote = '999999'" + Chr(13)
    SQL = SQL + "       AND  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND  Data " + MSqlDatBt(MDataPri(DatMax), MDataUlt(DatMax)) + Chr(13)
    SQL = SQL + "       AND  Credite = " + MSqlStr(Right(Resultado, 7)) + Chr(13)
    
    SQL = SQL + "       AND  Debite NOT IN (SELECT Redutor FROM ContPlano WHERE SUBSTR(Classificacao , 1,1) IN ('8','9') AND  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
    
    
    SQL = SQL + "      )" + Chr(13)
    Set TblConsLp = AbreTabela.SqlSELECT(SQL)
    '*************************************************************************************************************************
    VrResultado = MVal(TblConsLp(0))
    '*************************************************************************************************************************
    Set TblConsLp = Nothing
    '*************************************************************************************************************************

    '****************************************************************************************************************************
    SQL = " SELECT SUM(Total) AS VrCsll" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT SUM(-Valor) AS Total FROM ContLancamento " + Chr(13)
    SQL = SQL + "       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND Data " + MSqlDatBt(DatMin, DatMax) + Chr(13)
    SQL = SQL + "       AND Debite = " + MSqlStr(Right(Csll, 7)) + Chr(13)
    SQL = SQL + "       AND Lote <> " + MSqlStr("999999") + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       SELECT SUM(Valor) AS Total FROM ContLancamento " + Chr(13)
    SQL = SQL + "       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND Data " + MSqlDatBt(DatMin, DatMax) + Chr(13)
    SQL = SQL + "       AND Credite = " + MSqlStr(Right(Csll, 7)) + Chr(13)
    SQL = SQL + "       AND Lote <> " + MSqlStr("999999") + Chr(13)
    SQL = SQL + "      ) A"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        VrCsll = MVal(TblCons("VrCsll"))
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
        SQL = " SELECT SUM(Total) AS VrIrpj" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT SUM(-Valor) AS Total FROM ContLancamento " + Chr(13)
    SQL = SQL + "       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND Data " + MSqlDatBt(DatMin, DatMax) + Chr(13)
    SQL = SQL + "       AND Debite = " + MSqlStr(Right(Irpj, 7)) + Chr(13)
    SQL = SQL + "       AND Lote <> " + MSqlStr("999999") + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       SELECT SUM(Valor) AS Total FROM ContLancamento " + Chr(13)
    SQL = SQL + "       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND Data " + MSqlDatBt(DatMin, DatMax) + Chr(13)
    SQL = SQL + "       AND Credite = " + MSqlStr(Right(Irpj, 7)) + Chr(13)
    SQL = SQL + "       AND Lote <> " + MSqlStr("999999") + Chr(13)
    SQL = SQL + "      ) A"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        VrIrpj = MVal(TblCons("VrIrpj"))
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
   'TxtLucroLiquido = PFormat(VrResultado - VrCsll - VrIrpj, "999999999999#,##")
    TxtLucroLiquido = PFormat(VrResultado, "999999999999#,##")
    '****************************************************************************************************************************
    SQL = "SELECT SUM(Valor)" + Chr(13)
    SQL = SQL + " FROM  ContLacsATmp"
    SQL = SQL + " WHERE Ae = 'A'"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtAdicoes = PFormat(TblCons(0), "999999999999#,##")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT SUM(Valor)" + Chr(13)
    SQL = SQL + " FROM  ContLacsATmp"
    SQL = SQL + " WHERE Ae = 'E'"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtExclusoes = PFormat(TblCons(0), "999999999999#,##")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT SUM(Valor)" + Chr(13)
    SQL = SQL + " FROM  ContLacsATmp"
    SQL = SQL + " WHERE Ae = 'P'"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtCompensacoes = PFormat(TblCons(0), "999999999999#,##")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT SUM(Valor)" + Chr(13)
    SQL = SQL + " FROM  ContLacsATmp"
    SQL = SQL + " WHERE Ae = 'L'"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtLucro = PFormat(TblCons(0), "999999999999#,##")
    Set TblCons = Nothing
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub Gravar_Tabela()
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "##########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "LucroLiquido": CpoTxt(NCpo) = TxtLucroLiquido: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Adicoes": CpoTxt(NCpo) = TxtAdicoes: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Exclusoes": CpoTxt(NCpo) = TxtExclusoes: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "LucroAnterior": CpoTxt(NCpo) = TxtLucroAnterior: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Compensacoes": CpoTxt(NCpo) = TxtCompensacoes: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Lucro": CpoTxt(NCpo) = TxtLucro: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "PreJuizOOper": CpoTxt(NCpo) = TxtPreJuizoOper: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Lucroreal": CpoTxt(NCpo) = TxtLucroreal: CpoMas(NCpo) = "999999999999#.##"
'******************* LacsA ********************************
    SQL = "DELETE ContLacsA WHERE Registro = " + MSqlStr(TxtRegistro.Text)
    AbreTabela.SqlSELECT (SQL)
'******************* LacsB ********************************
    SQL = "DELETE ContLacsB WHERE Registro = " + MSqlStr(TxtRegistro.Text)
    AbreTabela.SqlSELECT (SQL)
'******************* LacsProcesso *************************
    SQL = "DELETE ContLacsProcesso WHERE Registro = " + MSqlStr(TxtRegistro.Text)
    AbreTabela.SqlSELECT (SQL)
'******************* IR ************************************
    SQL = "DELETE ContLacsIR WHERE Registro = " + MSqlStr(TxtRegistro.Text)
    AbreTabela.SqlSELECT (SQL)
'***********************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE ContLacs WHERE Registro = " + MSqlStr(TxtRegistro)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO ContLacs(" + Chr(13)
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
                    SQL = SQL + MSqlStr(MFormat(CpoTxt(A), CpoMas(A)))
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    SQL = SQL + MSqlStr(Left(CpoTxt(A), Val(Mid(CpoMas(A), 2))))
                End If
                If CpoMas(A) = "##/##/####" Then
                    SQL = SQL + MSqlDat(MFormatDH(CpoTxt(A), CpoMas(A), False))
                End If
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '******************* LacsA ********************************
        SQL = " UPDATE ContLacsATmp SET " + Chr(13)
        SQL = SQL + " ContLancamento = NULL" + Chr(13)
        SQL = SQL + " WHERE ContLancamento NOT IN (SELECT Registro FROM ContLancamento)"
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************
        SQL = "INSERT INTO ContLacsA "
        SQL = SQL + " SELECT * FROM ContLacsATmp WHERE Registro = " + MSqlStr(TxtRegistro.Text)
        AbreTabela.SqlSELECT (SQL)
        '******************* LacsB ********************************
        SQL = " UPDATE ContLacsBTmp SET " + Chr(13)
        SQL = SQL + " ContLancamento = NULL" + Chr(13)
        SQL = SQL + " WHERE ContLancamento NOT IN (SELECT Registro FROM ContLancamento)"
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************
        SQL = "INSERT INTO ContLacsB "
        SQL = SQL + " SELECT * FROM ContLacsBTmp WHERE Registro = " + MSqlStr(TxtRegistro.Text)
        AbreTabela.SqlSELECT (SQL)
        '******************* LacsProcesso *************************
        SQL = "INSERT INTO ContLacsProcesso "
        SQL = SQL + " SELECT * FROM ContLacsProcessoTmp WHERE Registro = " + MSqlStr(TxtRegistro.Text)
        AbreTabela.SqlSELECT (SQL)
        '******************* IR ************************************
        SQL = "INSERT INTO ContLacsIR "
        SQL = SQL + " SELECT * FROM ContLacsIRTmp WHERE Registro = " + MSqlStr(TxtRegistro.Text)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE ContLacs SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    CpoDad = MSqlStr(MFormat(CpoTxt(A), CpoMas(A)))
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoDad = MSqlStr(Trim(Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))))
                End If
                If CpoMas(A) = "##/##/####" Then
                    CpoDad = MSqlDat(MFormatDH(CpoTxt(A), CpoMas(A), False))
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
        '******************* LacsA ********************************
        SQL = " UPDATE ContLacsATmp SET " + Chr(13)
        SQL = SQL + " ContLancamento = NULL" + Chr(13)
        SQL = SQL + " WHERE ContLancamento NOT IN (SELECT Registro FROM ContLancamento)"
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************
        SQL = "INSERT INTO ContLacsA "
        SQL = SQL + " SELECT * FROM ContLacsATmp WHERE Registro = " + MSqlStr(TxtRegistro.Text)
        AbreTabela.SqlSELECT (SQL)
        '******************* LacsB ********************************
        SQL = " UPDATE ContLacsBTmp SET " + Chr(13)
        SQL = SQL + " ContLancamento = NULL" + Chr(13)
        SQL = SQL + " WHERE ContLancamento NOT IN (SELECT Registro FROM ContLancamento)"
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************
        SQL = "INSERT INTO ContLacsB "
        SQL = SQL + " SELECT * FROM ContLacsBTmp WHERE Registro = " + MSqlStr(TxtRegistro.Text)
        AbreTabela.SqlSELECT (SQL)
        '******************* LacsProcesso *************************
        SQL = "INSERT INTO ContLacsProcesso "
        SQL = SQL + " SELECT * FROM ContLacsProcessoTmp WHERE Registro = " + MSqlStr(TxtRegistro.Text)
        AbreTabela.SqlSELECT (SQL)
        '******************* IR ************************************
        SQL = "INSERT INTO ContLacsIR "
        SQL = SQL + " SELECT * FROM ContLacsIRTmp WHERE Registro = " + MSqlStr(TxtRegistro.Text)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************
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
    '***********************************************************
    If Opcao <> "C" Then TabNavegacao.Tab = 0
    '***********************************************************
    If TxtRegistro = "" Then Exit Sub
    FocoPoint = False
    TxtRegistro = ""
    TxtEmpresa = ""
    TxtData = ""
    TxtLucroLiquido = ""
    TxtAdicoes = ""
    TxtExclusoes = ""
    TxtLucroAnterior = ""
    TxtCompensacoes = ""
    TxtLucro = ""
    TxtPreJuizoOper = ""
    TxtLucroreal = ""
    LblEmpresaDescricao.Caption = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
'******************* LacsA ********************************
    ScrollLacsA = 0
    For A = 0 To 6
        TxtGridLacsA(A) = ""
    Next A
'***********************************************************
    On Error Resume Next
    SQL = "DELETE ContLacsATmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
'***********************************************************
    On Error Resume Next
    TblGridContLacsA.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridContLacsA.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridLacsA.DataSource = TblGridContLacsA
'******************* LacsB ********************************
    ScrollLacsB = 0
    For A = 0 To 8
        TxtGridLacsB(A) = ""
    Next A
'***********************************************************
    On Error Resume Next
    SQL = "DELETE ContLacsBTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
'***********************************************************
    On Error Resume Next
    TblGridContLacsB.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridContLacsB.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridLacsB.DataSource = TblGridContLacsB
'******************* LacsProcesso *************************
    ScrollLacsProcesso = 0
    For A = 0 To 4
        TxtGridLacsProcesso(A) = ""
    Next A
'***********************************************************
    On Error Resume Next
    SQL = "DELETE ContLacsProcessoTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
'***********************************************************
    On Error Resume Next
    TblGridContLacsProcesso.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridContLacsProcesso.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridLacsProcesso.DataSource = TblGridContLacsProcesso
'******************* IR ************************************
    ScrollIr = 0
    For A = 0 To 2
        TxtGridIr(A) = ""
    Next A
'***********************************************************
    On Error Resume Next
    SQL = "DELETE ContLacsIRTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
'***********************************************************
    On Error Resume Next
    TblGridContLacsIR.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridContLacsIR.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridIr.DataSource = TblGridContLacsIR
'***********************************************************
End Sub
Private Sub Botao_Gravar()
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*)FROM ContLacsIRTmp" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    QtdN650 = MVal(TblCons(0))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If QtdN650 = 0 Then
        MsgBox "Obrigatório ter Lançamentos" + Chr(13) + Chr(13) + "Imp.de Renda  -  N650...", vbInformation, "Atenção!!!"
        TabNavegacao.Tab = 4
        CmdIr(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
   'If CalculoOk = True Then
   '    MsgBox "Passe Calculo Automático" + Chr(13) + Chr(13) + "Imp.de Renda  -  N650...", vbInformation, "Atenção!!!"
   '    TabNavegacao.Tab = 4
   '    CmdIr(3).SetFocus
   '    Exit Sub
   'End If
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
        '************************************************************************************************************************
       'If TxtRegistro  = "" Then TxtRegistro.SetFocus:Exit Sub
       'If TxtEmpresa  = "" Then TxtEmpresa.SetFocus:Exit Sub
       'If TxtData  = "" Then TxtData.SetFocus:Exit Sub
       'If TxtLucroLiquido  = "" Then TxtLucroLiquido.SetFocus:Exit Sub
       'If TxtAdicoes  = "" Then TxtAdicoes.SetFocus:Exit Sub
       'If TxtExclusoes  = "" Then TxtExclusoes.SetFocus:Exit Sub
       'If TxtLucroAnterior  = "" Then TxtLucroAnterior.SetFocus:Exit Sub
       'If TxtCompensacoes  = "" Then TxtCompensacoes.SetFocus:Exit Sub
       'If TxtLucro  = "" Then TxtLucro.SetFocus:Exit Sub
       'If TxtPreJuizoOper  = "" Then TxtPreJuizoOper.SetFocus:Exit Sub
       'If TxtLucroreal  = "" Then TxtLucroreal.SetFocus:Exit Sub
        '************************************************************************************************************************
        If Opcao <> "C" Then
            Gravar.Enabled = True
            Gravar.SetFocus
        End If
End Sub
Private Sub PosicionarGrid()
'***********************************************************
'******************* LacsA ********************************
'***********************************************************
    PosL = 400
    ScrollLacsA.Min = 0
    ScrollLacsA.Value = 0
    ScrollLacsA.Max = 0
    For A = 0 To 6
        TxtGridLacsA(A).Alignment = DBGridLacsA.Columns(A).Alignment
        TxtGridLacsA(A).Top = 0
        TxtGridLacsA(A).Left = PosL
        TxtGridLacsA(A).Width = DBGridLacsA.Columns(A).Width
        ScrollLacsA.Max = ScrollLacsA.Max + DBGridLacsA.Columns(A).Width
        PosL = PosL + DBGridLacsA.Columns(A).Width
    Next A
'***********************************************************
    FraLacsAPrincipal.Caption = ""
    FraLacsA.Caption = ""
    FraLacsABase.Caption = ""
    FraLacsANavega.Caption = ""
    FraLacsADados.Caption = ""
    FraLacsABase.BorderStyle = 0
    FraLacsANavega.BorderStyle = 0
    FraLacsADados.BorderStyle = 0
    FraLacsABotao.BorderStyle = 0
'***********************************************************
    DBGridLacsA.Left = 100
    DBGridLacsA.Top = 50
    DBGridLacsA.Height = 1500
    DBGridLacsA.Width = PosL
'***********************************************************
    FraLacsA.Left = 100
    FraLacsA.Top = 150
    FraLacsA.Height = 2800
    FraLacsA.Width = 10300
'***********************************************************
    FraLacsABase.Left = 700
    FraLacsABase.Top = 120
    FraLacsABase.Height = 2100
    FraLacsABase.Width = PosL + 100
'***********************************************************
    FraLacsANavega.Left = 0
    FraLacsANavega.Top = 0
    FraLacsANavega.Height = 1550
    FraLacsANavega.Width = PosL + 200
'***********************************************************
    FraLacsADados.Left = 0
    FraLacsADados.Top = 1600
    FraLacsADados.Height = 500
    FraLacsADados.Width = PosL + 200
'***********************************************************
    FraLacsABotao.Left = 1000
    FraLacsABotao.Top = 2300
    FraLacsABotao.Height = 400
    FraLacsABotao.Width = 1300
'***********************************************************
    CmdLacsAFirst.Left = 100
    CmdLacsAFirst.Top = 500
    CmdLacsAFirst.Height = 300
    CmdLacsAFirst.Width = 300
'***********************************************************
    CmdLacsAPrevious.Left = 100
    CmdLacsAPrevious.Top = 800
    CmdLacsAPrevious.Height = 300
    CmdLacsAPrevious.Width = 300
'***********************************************************
    CmdLacsANext.Left = 100
    CmdLacsANext.Top = 1100
    CmdLacsANext.Height = 300
    CmdLacsANext.Width = 300
'***********************************************************
    CmdLacsALast.Left = 100
    CmdLacsALast.Top = 1400
    CmdLacsALast.Height = 300
    CmdLacsALast.Width = 300
'***********************************************************
    CmdLacsAScroll.Left = 500
'***********************************************************
'******************* LacsB ********************************
'***********************************************************
    PosL = 400
    ScrollLacsB.Min = 0
    ScrollLacsB.Value = 0
    ScrollLacsB.Max = 0
    For A = 0 To 8
        TxtGridLacsB(A).Alignment = DBGridLacsB.Columns(A).Alignment
        TxtGridLacsB(A).Top = 0
        TxtGridLacsB(A).Left = PosL
        TxtGridLacsB(A).Width = DBGridLacsB.Columns(A).Width
        ScrollLacsB.Max = ScrollLacsB.Max + DBGridLacsB.Columns(A).Width
        PosL = PosL + DBGridLacsB.Columns(A).Width
    Next A
'***********************************************************
    FraLacsBPrincipal.Caption = ""
    FraLacsB.Caption = ""
    FraLacsBBase.Caption = ""
    FraLacsBNavega.Caption = ""
    FraLacsBDados.Caption = ""
    FraLacsBBase.BorderStyle = 0
    FraLacsBNavega.BorderStyle = 0
    FraLacsBDados.BorderStyle = 0
    FraLacsBBotao.BorderStyle = 0
'***********************************************************
    DBGridLacsB.Left = 100
    DBGridLacsB.Top = 50
    DBGridLacsB.Height = 1500
    DBGridLacsB.Width = PosL
'***********************************************************
    FraLacsB.Left = 100
    FraLacsB.Top = 150
    FraLacsB.Height = 2800
    FraLacsB.Width = 10300
'***********************************************************
    FraLacsBBase.Left = 700
    FraLacsBBase.Top = 120
    FraLacsBBase.Height = 2100
    FraLacsBBase.Width = PosL + 100
'***********************************************************
    FraLacsBNavega.Left = 0
    FraLacsBNavega.Top = 0
    FraLacsBNavega.Height = 1550
    FraLacsBNavega.Width = PosL + 200
'***********************************************************
    FraLacsBDados.Left = 0
    FraLacsBDados.Top = 1600
    FraLacsBDados.Height = 500
    FraLacsBDados.Width = PosL + 200
'***********************************************************
    FraLacsBBotao.Left = 1000
    FraLacsBBotao.Top = 2300
    FraLacsBBotao.Height = 400
    FraLacsBBotao.Width = 1300
'***********************************************************
    CmdLacsBFirst.Left = 100
    CmdLacsBFirst.Top = 500
    CmdLacsBFirst.Height = 300
    CmdLacsBFirst.Width = 300
'***********************************************************
    CmdLacsBPrevious.Left = 100
    CmdLacsBPrevious.Top = 800
    CmdLacsBPrevious.Height = 300
    CmdLacsBPrevious.Width = 300
'***********************************************************
    CmdLacsBNext.Left = 100
    CmdLacsBNext.Top = 1100
    CmdLacsBNext.Height = 300
    CmdLacsBNext.Width = 300
'***********************************************************
    CmdLacsBLast.Left = 100
    CmdLacsBLast.Top = 1400
    CmdLacsBLast.Height = 300
    CmdLacsBLast.Width = 300
'***********************************************************
    CmdLacsBScroll.Left = 500
'***********************************************************
'******************* LacsProcesso *************************
'***********************************************************
    PosL = 400
    ScrollLacsProcesso.Min = 0
    ScrollLacsProcesso.Value = 0
    ScrollLacsProcesso.Max = 0
    For A = 0 To 4
        TxtGridLacsProcesso(A).Alignment = DBGridLacsProcesso.Columns(A).Alignment
        TxtGridLacsProcesso(A).Top = 0
        TxtGridLacsProcesso(A).Left = PosL
        TxtGridLacsProcesso(A).Width = DBGridLacsProcesso.Columns(A).Width
        ScrollLacsProcesso.Max = ScrollLacsProcesso.Max + DBGridLacsProcesso.Columns(A).Width
        PosL = PosL + DBGridLacsProcesso.Columns(A).Width
    Next A
'***********************************************************
    FraLacsProcessoPrincipal.Caption = ""
    FraLacsProcesso.Caption = ""
    FraLacsProcessoBase.Caption = ""
    FraLacsProcessoNavega.Caption = ""
    FraLacsProcessoDados.Caption = ""
    FraLacsProcessoBase.BorderStyle = 0
    FraLacsProcessoNavega.BorderStyle = 0
    FraLacsProcessoDados.BorderStyle = 0
    FraLacsProcessoBotao.BorderStyle = 0
'***********************************************************
    DBGridLacsProcesso.Left = 100
    DBGridLacsProcesso.Top = 50
    DBGridLacsProcesso.Height = 1500
    DBGridLacsProcesso.Width = PosL
'***********************************************************
    FraLacsProcesso.Left = 100
    FraLacsProcesso.Top = 150
    FraLacsProcesso.Height = 2800
    FraLacsProcesso.Width = 10300
'***********************************************************
    FraLacsProcessoBase.Left = 700
    FraLacsProcessoBase.Top = 120
    FraLacsProcessoBase.Height = 2100
    FraLacsProcessoBase.Width = PosL + 100
'***********************************************************
    FraLacsProcessoNavega.Left = 0
    FraLacsProcessoNavega.Top = 0
    FraLacsProcessoNavega.Height = 1550
    FraLacsProcessoNavega.Width = PosL + 200
'***********************************************************
    FraLacsProcessoDados.Left = 0
    FraLacsProcessoDados.Top = 1600
    FraLacsProcessoDados.Height = 500
    FraLacsProcessoDados.Width = PosL + 200
'***********************************************************
    FraLacsProcessoBotao.Left = 1000
    FraLacsProcessoBotao.Top = 2300
    FraLacsProcessoBotao.Height = 400
    FraLacsProcessoBotao.Width = 1300
'***********************************************************
    CmdLacsProcessoFirst.Left = 100
    CmdLacsProcessoFirst.Top = 500
    CmdLacsProcessoFirst.Height = 300
    CmdLacsProcessoFirst.Width = 300
'***********************************************************
    CmdLacsProcessoPrevious.Left = 100
    CmdLacsProcessoPrevious.Top = 800
    CmdLacsProcessoPrevious.Height = 300
    CmdLacsProcessoPrevious.Width = 300
'***********************************************************
    CmdLacsProcessoNext.Left = 100
    CmdLacsProcessoNext.Top = 1100
    CmdLacsProcessoNext.Height = 300
    CmdLacsProcessoNext.Width = 300
'***********************************************************
    CmdLacsProcessoLast.Left = 100
    CmdLacsProcessoLast.Top = 1400
    CmdLacsProcessoLast.Height = 300
    CmdLacsProcessoLast.Width = 300
'***********************************************************
    CmdLacsProcessoScroll.Left = 500
'***********************************************************
'***********************************************************
'******************* IR ************************************
'***********************************************************
    PosL = 400
    ScrollIr.Min = 0
    ScrollIr.Value = 0
    ScrollIr.Max = 0
    For A = 0 To 2
        TxtGridIr(A).Alignment = DBGridIr.Columns(A).Alignment
        TxtGridIr(A).Top = 0
        TxtGridIr(A).Left = PosL
        TxtGridIr(A).Width = DBGridIr.Columns(A).Width
        ScrollIr.Max = ScrollIr.Max + DBGridIr.Columns(A).Width
        PosL = PosL + DBGridIr.Columns(A).Width
    Next A
'***********************************************************
    FraIrPrincipal.Caption = ""
    FraIr.Caption = ""
    FraIrBase.Caption = ""
    FraIrNavega.Caption = ""
    FraIrDados.Caption = ""
    FraIrBase.BorderStyle = 0
    FraIrNavega.BorderStyle = 0
    FraIrDados.BorderStyle = 0
    FraIrBotao.BorderStyle = 0
'***********************************************************
    DBGridIr.Left = 100
    DBGridIr.Top = 50
    DBGridIr.Height = 1500
    DBGridIr.Width = PosL
'***********************************************************
    FraIr.Left = 100
    FraIr.Top = 150
    FraIr.Height = 2800
    FraIr.Width = 10300
'***********************************************************
    FraIrBase.Left = 700
    FraIrBase.Top = 120
    FraIrBase.Height = 2100
    FraIrBase.Width = PosL + 100
'***********************************************************
    FraIrNavega.Left = 0
    FraIrNavega.Top = 0
    FraIrNavega.Height = 1550
    FraIrNavega.Width = PosL + 200
'***********************************************************
    FraIrDados.Left = 0
    FraIrDados.Top = 1600
    FraIrDados.Height = 500
    FraIrDados.Width = PosL + 200
'***********************************************************
    FraIrBotao.Left = 1000
    FraIrBotao.Top = 2300
    FraIrBotao.Height = 400
    FraIrBotao.Width = 1300
'***********************************************************
    CmdIrFirst.Left = 100
    CmdIrFirst.Top = 500
    CmdIrFirst.Height = 300
    CmdIrFirst.Width = 300
'***********************************************************
    CmdIrPrevious.Left = 100
    CmdIrPrevious.Top = 800
    CmdIrPrevious.Height = 300
    CmdIrPrevious.Width = 300
'***********************************************************
    CmdIrNext.Left = 100
    CmdIrNext.Top = 1100
    CmdIrNext.Height = 300
    CmdIrNext.Width = 300
'***********************************************************
    CmdIrLast.Left = 100
    CmdIrLast.Top = 1400
    CmdIrLast.Height = 300
    CmdIrLast.Width = 300
'***********************************************************
    CmdIrScroll.Left = 500
'***********************************************************
End Sub
Private Sub ScrollLacsA_Change()
'******************* LacsA ********************************
    FraLacsANavega.Left = -ScrollLacsA.Value
    FraLacsADados.Left = -ScrollLacsA.Value
End Sub
Private Sub ScrollLacsB_Change()
'******************* LacsB ********************************
    FraLacsBNavega.Left = -ScrollLacsB.Value
    FraLacsBDados.Left = -ScrollLacsB.Value
End Sub
Private Sub ScrollLacsProcesso_Change()
'******************* LacsProcesso *************************
    FraLacsProcessoNavega.Left = -ScrollLacsProcesso.Value
    FraLacsProcessoDados.Left = -ScrollLacsProcesso.Value
End Sub
Private Sub ScrollIR_Change()
'******************* IR ************************************
    FraIrNavega.Left = -ScrollIr.Value
    FraIrDados.Left = -ScrollIr.Value
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
'***********************************************************
    If TxtRegistro = "" Then
        TabNavegacao.Tab = 0
        Exit Sub
    End If
'***********************************************************
    If Opcao = "I" Or Opcao = "A" Then
       FraLacsADados.Enabled = True
       FraLacsBDados.Enabled = True
       FraLacsProcessoDados.Enabled = True
    Else
       FraLacsADados.Enabled = False
       FraLacsBDados.Enabled = False
       FraLacsProcessoDados.Enabled = False
    End If
'***********************************************************
    If TabNavegacao.Tab = 1 Then
        If Opcao = "I" Or Opcao = "A" Then
           CmdLacsA_Click (0)
        Else
           CmdLacsA(0).SetFocus
        End If
    End If
'***********************************************************
    If TabNavegacao.Tab = 2 Then
        If Opcao = "I" Or Opcao = "A" Then
           CmdLacsB_Click (0)
        Else
           CmdLacsB(0).SetFocus
        End If
    End If
'***********************************************************
    If TabNavegacao.Tab = 3 Then
        If Opcao = "I" Or Opcao = "A" Then
           CmdLacsProcesso_Click (0)
        Else
           CmdLacsProcesso(0).SetFocus
        End If
    End If
'***********************************************************
    If TabNavegacao.Tab = 4 Then
        If Opcao = "I" Or Opcao = "A" Then
           CmdIR_Click (0)
        Else
           CmdIr(0).SetFocus
        End If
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
        OptRegistro.Visible = True
        OptEmpresa.Visible = True
        Navega.Visible = True
        DoEvents
        OptRegistro.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "ContLacs.Rpt"
        Imprimir.WindowTitle = "Relatório de Cadastro de ContLacs"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridContLacs.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
        Exit Sub
    End If
    If Button.Key = "CmdSobre" Then
        HelpPdf = "F:\Integrado\Help\" + Mid(Me.Name, 4) + ".Pdf"
        ViewPdf (HelpPdf)
        Exit Sub
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        If Registro <> TxtRegistro Then
            SQL = "SELECT Registro FROM CadContLacs WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblContLacs = AbreTabela.SqlSELECT(SQL)
            If Not (TblContLacs.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção!!!"
                TxtRegistro.SetFocus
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
    TblContLacs.MoveFirst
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
    If TblContLacs.BOF Then Exit Sub
    TblContLacs.MovePrevious
    If TblContLacs.BOF Then Exit Sub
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
    If TblContLacs.EOF Then Exit Sub
    TblContLacs.MoveNext
    If TblContLacs.EOF Then Exit Sub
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
    TblContLacs.MoveLast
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
    Navega.SelStart = TblContLacs.AbsolutePosition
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
    TblContLacs.MoveFirst
    TblContLacs.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM ContLacs"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM ContLacs"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Registro"
    Set TblContLacs = AbreTabela.SqlSELECT(SQL)
    TblContLacs.MoveFirst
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
Private Sub OptEmpresa_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM ContLacs"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM ContLacs"
    SQ = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblContLacs = AbreTabela.SqlSELECT(SQL)
    TblContLacs.MoveFirst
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
Private Sub TxtRegistro_GotFocus()
    If Opcao = "" Then Exit Sub
    If Opcao = "I" Then
        If TxtRegistro = "" Then
            '***********************************************************
            SQL = "SELECT Max(Registro) FROM ContLacs" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            TxtRegistro = TblWorkEmp("Empresa") + Mid(MFormat(MVal(TblCons(0)) + 1, "##########"), 3)
            Set TblCons = Nothing
            '***********************************************************
            TxtRegistro.Locked = True
        End If
        TxtRegistro.Locked = False
    End If
    MensStatusBar "[F1]-Grid"
    TxtRegistro.SelStart = 0
    TxtRegistro.SelLength = Len(TxtRegistro)
    TxtRegistro.BackColor = &H80000016
End Sub
Private Sub TxtRegistro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistro = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtRegistro
        FrmGridContLacs.Show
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtRegistro = "" Then
            Limpa_Campos
            Ativa_Botao
            Exit Sub
        End If
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegistro_LostFocus()
    TxtRegistro.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If TxtRegistro = "" Then Exit Sub
    TxtRegistro = TblWorkEmp("Empresa") + Mid(MFormat(TxtRegistro, "##########"), 3)
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    If TxtData = "" Then TxtData = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    DispLblNavegacao
    SQL = "SELECT Registro FROM ContLacs WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblContLacs = AbreTabela.SqlSELECT(SQL)
    If Not (TblContLacs.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção!!!"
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
            MsgBox "Não Cadastrado", vbInformation, "Atenção!!!"
            TxtRegistro.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtEmpresa_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtEmpresa.SelStart = 0
    TxtEmpresa.SelLength = Len(TxtEmpresa)
    TxtEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtEmpresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEmpresa = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtEmpresa
        FrmGridEmpresa.Show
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmpresa_LostFocus()
    TxtEmpresa.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtEmpresa) <> 0 Then
        TxtEmpresa = MFormat(TxtEmpresa, "##")
        DescricaoEmpresa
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
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção!!!"
            TxtEmpresa = ""
            TxtEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM ContContador" + Chr(13)
    SQL = SQL + " WHERE Empresa =" + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not TblCons.EOF Then
        Resultado = TblCons("Resultado")
        Csll = TblCons("Csll")
        Irpj = TblCons("Irpj")
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub TxtData_GotFocus()
    If TxtRegistro <> "" And (TxtData = "" Or Val(TxtData) = 0) Then
        '****************************************************************************************************************************
        If Apuracao = "M" Then DatMin = MDataPri(TblWorkEmp("Data")): DatMax = MDataUlt(TblWorkEmp("Data"))
        If Apuracao = "T" And Format(TblWorkEmp("Data"), "MM") >= "01" And Format(TblWorkEmp("Data"), "MM") <= "03" Then DatMin = "01/01/" + Format(TblWorkEmp("Data"), "YYYY"): DatMax = "31/03/" + Format(TblWorkEmp("Data"), "YYYY")
        If Apuracao = "T" And Format(TblWorkEmp("Data"), "MM") >= "04" And Format(TblWorkEmp("Data"), "MM") <= "06" Then DatMin = "01/04/" + Format(TblWorkEmp("Data"), "YYYY"): DatMax = "30/06/" + Format(TblWorkEmp("Data"), "YYYY")
        If Apuracao = "T" And Format(TblWorkEmp("Data"), "MM") >= "07" And Format(TblWorkEmp("Data"), "MM") <= "09" Then DatMin = "01/07/" + Format(TblWorkEmp("Data"), "YYYY"): DatMax = "30/09/" + Format(TblWorkEmp("Data"), "YYYY")
        If Apuracao = "T" And Format(TblWorkEmp("Data"), "MM") >= "10" And Format(TblWorkEmp("Data"), "MM") <= "12" Then DatMin = "01/10/" + Format(TblWorkEmp("Data"), "YYYY"): DatMax = "31/12/" + Format(TblWorkEmp("Data"), "YYYY")
        If Apuracao = "A" Then DatMin = "01/01/" + Format(TblWorkEmp("Data"), "YYYY"): DatMax = "31/12/" + Format(TblWorkEmp("Data"), "YYYY")
        '****************************************************************************************************************************
        TxtData = DatMax
    End If
    TxtData.SelStart = 0
    TxtData.SelLength = Len(TxtData)
    TxtData.BackColor = &H80000016
End Sub
Private Sub TxtData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtData_KeyPress(KeyAscii As Integer)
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
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
    If Len(TxtData) <> 0 Then
        Set Foco = Me.TxtData
        TxtData = MFormat(TxtData, "##/##/####")
    End If
End Sub
Private Sub TxtLucroLiquido_GotFocus()
    TxtLucroLiquido.SelStart = 0
    TxtLucroLiquido.SelLength = Len(TxtLucroLiquido)
    TxtLucroLiquido.BackColor = &H80000016
End Sub
Private Sub TxtLucroLiquido_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLucroLiquido_KeyPress(KeyAscii As Integer)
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
Private Sub TxtLucroLiquido_LostFocus()
    TxtLucroLiquido.BackColor = &H80000005
    If Len(TxtLucroLiquido) <> 0 Then
        TxtLucroLiquido = MFormat(TxtLucroLiquido, "999999999999#,##")
    End If
End Sub
Private Sub TxtAdicoes_GotFocus()
    TxtAdicoes.SelStart = 0
    TxtAdicoes.SelLength = Len(TxtAdicoes)
    TxtAdicoes.BackColor = &H80000016
End Sub
Private Sub TxtAdicoes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAdicoes_KeyPress(KeyAscii As Integer)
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
Private Sub TxtAdicoes_LostFocus()
    TxtAdicoes.BackColor = &H80000005
    If Len(TxtAdicoes) <> 0 Then
        TxtAdicoes = MFormat(TxtAdicoes, "999999999999#,##")
    End If
End Sub
Private Sub TxtExclusoes_GotFocus()
    TxtExclusoes.SelStart = 0
    TxtExclusoes.SelLength = Len(TxtExclusoes)
    TxtExclusoes.BackColor = &H80000016
End Sub
Private Sub TxtExclusoes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtExclusoes_KeyPress(KeyAscii As Integer)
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
Private Sub TxtExclusoes_LostFocus()
    TxtExclusoes.BackColor = &H80000005
    If Len(TxtExclusoes) <> 0 Then
        TxtExclusoes = MFormat(TxtExclusoes, "999999999999#,##")
    End If
End Sub
Private Sub CmdLucroLiquido_Click()
    Calcular
End Sub
Private Sub CmdLucroAnterior_Click()
    BuscarSaldo
End Sub
Private Sub TxtLucroAnterior_GotFocus()
    TxtLucroAnterior.SelStart = 0
    TxtLucroAnterior.SelLength = Len(TxtLucroAnterior)
    TxtLucroAnterior.BackColor = &H80000016
End Sub
Private Sub TxtLucroAnterior_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLucroAnterior_KeyPress(KeyAscii As Integer)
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
Private Sub TxtLucroAnterior_LostFocus()
    TxtLucroAnterior.BackColor = &H80000005
    If Len(TxtLucroAnterior) <> 0 Then
        TxtLucroAnterior = MFormat(TxtLucroAnterior, "999999999999#,##")
        DisplayLacsB
    End If
End Sub
Private Sub TxtCompensacoes_GotFocus()
    TxtCompensacoes.SelStart = 0
    TxtCompensacoes.SelLength = Len(TxtCompensacoes)
    TxtCompensacoes.BackColor = &H80000016
End Sub
Private Sub TxtCompensacoes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCompensacoes_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCompensacoes_LostFocus()
    TxtCompensacoes.BackColor = &H80000005
    If Len(TxtCompensacoes) <> 0 Then
        TxtCompensacoes = MFormat(TxtCompensacoes, "999999999999#,##")
    End If
End Sub
Private Sub TxtLucro_GotFocus()
    TxtLucro.SelStart = 0
    TxtLucro.SelLength = Len(TxtLucro)
    TxtLucro.BackColor = &H80000016
End Sub
Private Sub TxtLucro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLucro_KeyPress(KeyAscii As Integer)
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
Private Sub TxtLucro_LostFocus()
    TxtLucro.BackColor = &H80000005
    If Len(TxtLucro) <> 0 Then
        TxtLucro = MFormat(TxtLucro, "999999999999#,##")
    End If
End Sub
Private Sub CmdPrejuizoOper_Click()
    BuscarSaldo
End Sub
Private Sub TxtPreJuizoOper_GotFocus()
    TxtPreJuizoOper.SelStart = 0
    TxtPreJuizoOper.SelLength = Len(TxtPreJuizoOper)
    TxtPreJuizoOper.BackColor = &H80000016
End Sub
Private Sub TxtPreJuizoOper_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPreJuizoOper_KeyPress(KeyAscii As Integer)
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
Private Sub TxtPreJuizoOper_LostFocus()
    TxtPreJuizoOper.BackColor = &H80000005
    If Len(TxtPreJuizoOper) <> 0 Then
        TxtPreJuizoOper = MFormat(TxtPreJuizoOper, "999999999999#,##")
        DisplayLacsB
    End If
End Sub
Private Sub CmdLucroReal_Click()
    '***********************************************************
    SQL = " SELECT SUM(Debito) AS Debito,SUM(Credito) AS Credito" + Chr(13)
    SQL = SQL + " FROM ContLacsBTmp" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro.Text) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Debito = MVal(TblCons("Debito"))
    Credito = MVal(TblCons("Credito"))
    Set TblCons = Nothing
    '***********************************************************
    
    'darlan pediu para tirar em 23/07/2025
    
   ' Debito = 0
   ' Credito = 0
    '***********************************************************
    
    
   'If MVal(TxtLucroLiquido) + MVal(TxtAdicoes) - MVal(TxtExclusoes) - MVal(TxtCompensacoes) - MVal(TxtPreJuizoOper) + Debito - Credito > 0 Then
       TxtLucroreal = MFormat(MVal(TxtLucroLiquido) + MVal(TxtAdicoes) - MVal(TxtExclusoes) - MVal(TxtCompensacoes) - MVal(TxtPreJuizoOper) + Debito - Credito, "999999999999#,##")
   'Else
   '   TxtLucroreal = MFormat(0, "999999999999#,##")
   'End If
   
   
   
   TxtLucroreal = MFormat(MVal(TxtLucroLiquido) + MVal(TxtAdicoes) - MVal(TxtExclusoes) - MVal(TxtCompensacoes) - MVal(TxtPreJuizoOper) - Debito + Credito, "999999999999#,##")

End Sub
Private Sub TxtLucroreal_GotFocus()
    TxtLucroreal.SelStart = 0
    TxtLucroreal.SelLength = Len(TxtLucroreal)
    TxtLucroreal.BackColor = &H80000016
End Sub
Private Sub TxtLucroreal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLucroreal_KeyPress(KeyAscii As Integer)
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
        TabNavegacao.Tab = 1
        'SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLucroreal_LostFocus()
    TxtLucroreal.BackColor = &H80000005
    If Len(TxtLucroreal) <> 0 Then
        TxtLucroreal = MFormat(TxtLucroreal, "999999999999#,##")
    End If
End Sub
Private Sub BuscarSaldo()
    TxtLucroAnterior = "0,00"
    TxtPreJuizoOper = "0,00"
'''    '---------------------------------------------------------
'''    SQL = "SELECT Apuracao FROM  ContLalurCfg WHERE Empresa = " + MSqlStr(TxtEmpresa)
'''    Set TblCons = AbreTabela.SqlSELECT(SQL)
'''    Apuracao = TblCons("Apuracao")
'''    Set TblCons = Nothing
    '---------------------------------------------------------
    MesAnt = TxtData
    If Apuracao = "M" Then MesAnt = MDataAnt(MesAnt)
    If Apuracao = "T" Then
        For A = 1 To 3
            MesAnt = MDataAnt(MesAnt)
        Next A
    End If
    If Apuracao = "A" Then
        For A = 1 To 12
            MesAnt = MDataAnt(MesAnt)
        Next A
    End If
'''    '---------------------------------------------------------
'''    SQL = "SELECT Atual FROM ContLacsB" + Chr(13)
'''    SQL = SQL + " WHERE (Registro,Sequencia)  IN (SELECT B.Registro,MAX(B.Sequencia) FROM ContLacs L,ContLacsB B" + Chr(13)
'''    SQL = SQL + "                                 WHERE L.Registro = B.Registro" + Chr(13)
'''    SQL = SQL + "                                 AND   L.Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
'''    SQL = SQL + "                                 AND   L.Data = " + MSqlDat(MDataUlt(MesAnt)) + Chr(13)
'''    SQL = SQL + "                                 GROUP BY B.Registro" + Chr(13)
'''    SQL = SQL + "                                )" + Chr(13)
'''    Set TblCons = AbreTabela.SqlSELECT(SQL)
'''    If Not (TblCons.EOF) Then
'''      'If TblCons("Atual") > 0 Then
'''       If TblCons("Atual") < 0 Then
'''          TxtLucroAnterior = MFormat(TblCons("Atual"), "999999999999#,##")
'''       Else
'''         'TxtPreJuizoOper = MFormat(Abs(TblCons("Atual")), "999999999999#,##")
'''         TxtLucroAnterior = MFormat(-TblCons("Atual"), "999999999999#,##")
'''       End If
'''    End If
'''    Set TblCons = Nothing

    '---------------------------------------------------------
    If Apuracao = "A" Or Format(TxtData, "MM") = "01" Or Format(TxtData, "MM") = "03" Then
        Atual = 0
    Else
        SQL = "SELECT LucroReal, LucroAnterior FROM  ContLacs WHERE Empresa = " + MSqlStr(TxtEmpresa) + " AND Data = " + MSqlDat(MDataUlt(MesAnt)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Atual = TblCons("LucroReal")
            Ant = TblCons("LucroReal") + TblCons("LucroAnterior")
        Else
            Atual = 0
            Ant = 0
        End If
        Set TblCons = Nothing
        '---------------------------------------------------------
        SQL = " SELECT Atual" + Chr(13)
        SQL = SQL + " FROM   ContLacsB" + Chr(13)
        SQL = SQL + " WHERE  (Registro,Sequencia) IN (" + Chr(13)
        SQL = SQL + "                                 SELECT Registro,Max (Sequencia)" + Chr(13)
        SQL = SQL + "                                 FROM   ContLacsB" + Chr(13)
        SQL = SQL + "                                 WHERE SUBSTR (Registro,1,2) = " + MSqlStr(TxtEmpresa) + Chr(13)
        SQL = SQL + "                                 AND   Data = " + MSqlDat(MDataUlt(MesAnt)) + Chr(13)
        SQL = SQL + "                                 GROUP BY Registro" + Chr(13)
        SQL = SQL + "                                )" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Ant = TblCons("Atual")
        Else
            Atual = 0
            Ant = 0
        End If
        Set TblCons = Nothing
    End If
    '---------------------------------------------------------
    TxtLucroAnterior = MFormat(Atual, "999999999999#,##")
    '---------------------------------------------------------
End Sub
'***********************************************************
'******************* LacsA ********************************
'***********************************************************
Private Sub CmdLacsA_GotFocus(Index As Integer)
    ScrollLacsA.Value = 0
    FraLacsANavega.Left = 0
End Sub
Private Sub CmdLacsA_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdLacsA_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdLacsA(Index).SetFocus
End Sub
Private Sub CmdLacsA_Click(Index As Integer)
    If TxtRegistro = "" Then Exit Sub
    If ColunaLacsASel = "" Then ColunaLacsASel = "Sequencia"
    If Index = 3 Then
        '***********************************************************
        If Apuracao = "0" Then Apuracao = "A"
        If Apuracao = "M" Then DatMin = MDataPri(TxtData): DatMax = MDataUlt(TxtData)
        If Apuracao = "T" And Format(TxtData, "MM") >= "01" And Format(TxtData, "MM") <= "03" Then DatMin = "01/01/" + Format(TxtData, "YYYY"): DatMax = "31/03/" + Format(TxtData, "YYYY")
        If Apuracao = "T" And Format(TxtData, "MM") >= "04" And Format(TxtData, "MM") <= "06" Then DatMin = "01/04/" + Format(TxtData, "YYYY"): DatMax = "30/06/" + Format(TxtData, "YYYY")
        If Apuracao = "T" And Format(TxtData, "MM") >= "07" And Format(TxtData, "MM") <= "09" Then DatMin = "01/07/" + Format(TxtData, "YYYY"): DatMax = "30/09/" + Format(TxtData, "YYYY")
        If Apuracao = "T" And Format(TxtData, "MM") >= "10" And Format(TxtData, "MM") <= "12" Then DatMin = "01/10/" + Format(TxtData, "YYYY"): DatMax = "31/12/" + Format(TxtData, "YYYY")
        If Apuracao = "A" Then DatMin = "01/01/" + Format(TxtData, "YYYY"): DatMax = "31/12/" + Format(TxtData, "YYYY")
        '***********************************************************
        SQL = "DELETE ContLacsATmp" + Chr(13)
        SQL = SQL + " WHERE ContLancamento <> '0000000000'"
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************
        SQL = "SELECT Max(Sequencia) FROM ContLacsATmp"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Sequencial = TblCons(0)
        Set TblCons = Nothing
        '***********************************************************
        SQL = "INSERT INTO ContLacsATmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "ContLancamento" + ", " + Chr(13)
        SQL = SQL + "Data" + ", " + Chr(13)
        SQL = SQL + "Valor" + ", " + Chr(13)
        SQL = SQL + "Ae" + ", " + Chr(13)
        SQL = SQL + "Classificacao" + ", " + Chr(13)
        SQL = SQL + "Historico" + ") " + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro.Text) + ", " + Chr(13)
        SQL = SQL + "LPAD((ROWNUM + " + MSqlNum(Sequencial) + ") ,5,'0') AS Sequencia," + Chr(13)
        SQL = SQL + " Registro AS ContLancamento," + Chr(13)
        SQL = SQL + " Data," + Chr(13)
        SQL = SQL + " Valor," + Chr(13)
        SQL = SQL + " Ae," + Chr(13)
        SQL = SQL + " Classificacao," + Chr(13)
        SQL = SQL + " Historico" + Chr(13)
        SQL = SQL + " FROM (" + Chr(13)
        SQL = SQL + "       SELECT L.Registro," + Chr(13)
        SQL = SQL + "              L.Data," + Chr(13)
        SQL = SQL + "              L.Valor," + Chr(13)
        SQL = SQL + "             'A' AS Ae," + Chr(13)
        SQL = SQL + "              P.Classificacao," + Chr(13)
        SQL = SQL + "              L.Historico" + Chr(13)
        SQL = SQL + "       FROM ContLancamento L," + Chr(13)
        SQL = SQL + "            ContPlano P" + Chr(13)
        SQL = SQL + "       WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "       AND   L.Data " + MSqlDatBt(DatMin, DatMax) + Chr(13)
        SQL = SQL + "       AND   L.Empresa = P.Empresa" + Chr(13)
        SQL = SQL + "       AND   L.Debite = P.Redutor" + Chr(13)
        SQL = SQL + "       AND   P.Lacs = 'A'" + Chr(13)
        SQL = SQL + "       UNION" + Chr(13)
        SQL = SQL + "       SELECT L.Registro," + Chr(13)
        SQL = SQL + "              L.Data," + Chr(13)
        SQL = SQL + "              L.Valor," + Chr(13)
        SQL = SQL + "             'E' AS Ae," + Chr(13)
        SQL = SQL + "              P.Classificacao," + Chr(13)
        SQL = SQL + "              L.Historico" + Chr(13)
        SQL = SQL + "       FROM ContLancamento L," + Chr(13)
        SQL = SQL + "            ContPlano P" + Chr(13)
        SQL = SQL + "       WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "       AND   L.Data " + MSqlDatBt(DatMin, DatMax) + Chr(13)
        SQL = SQL + "       AND   L.Empresa = P.Empresa" + Chr(13)
        SQL = SQL + "       AND   L.Credite = P.Redutor" + Chr(13)
        SQL = SQL + "       AND   P.Lacs = 'E'" + Chr(13)
        SQL = SQL + "       UNION" + Chr(13)
        SQL = SQL + "       SELECT L.Registro," + Chr(13)
        SQL = SQL + "              L.Data," + Chr(13)
        SQL = SQL + "              L.Valor," + Chr(13)
        SQL = SQL + "             'C' AS Ae," + Chr(13)
        SQL = SQL + "              P.Classificacao," + Chr(13)
        SQL = SQL + "              L.Historico" + Chr(13)
        SQL = SQL + "       FROM ContLancamento L," + Chr(13)
        SQL = SQL + "            ContPlano P" + Chr(13)
        SQL = SQL + "       WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "       AND   L.Data " + MSqlDatBt(DatMin, DatMax) + Chr(13)
        SQL = SQL + "       AND   L.Empresa = P.Empresa" + Chr(13)
        SQL = SQL + "       AND   L.Credite = P.Redutor" + Chr(13)
        SQL = SQL + "       AND   P.Lacs = 'C'" + Chr(13)
        SQL = SQL + "       )" + Chr(13)
        SQL = SQL + " ORDER BY Data,Registro" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
1000
        SQL = "DROP SEQUENCE " + "T" + UsuarioCodigo + "_RODA_SEQ"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "CREATE SEQUENCE " + "T" + UsuarioCodigo + "_RODA_SEQ INCREMENT BY 1 START WITH 1 CACHE 500"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        If SequenceExiste("T" + UsuarioCodigo + "_RODA_SEQ") = False Then GoTo 1000
        '****************************************************************************************************************************
        SQL = "UPDATE ContLacsATmp SET  Sequencia = TRIM(TO_CHAR(" + "T" + UsuarioCodigo + "_RODA_SEQ.NEXTVAL , '00000'))"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        GoTo 10000
    End If
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " ContLacsATmp.Sequencia As " + DBGridLacsA.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " ContLacsATmp.ContLancamento As " + DBGridLacsA.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " ContLacsATmp.Data As " + DBGridLacsA.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " ContLacsATmp.Valor As " + DBGridLacsA.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " ContLacsATmp.Ae As " + DBGridLacsA.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " ContLacsATmp.Classificacao As " + DBGridLacsA.Columns(5).DataField + " , " + Chr(13)
        SQL = SQL + " ContLacsATmp.Historico As " + DBGridLacsA.Columns(6).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  ContLacsATmp" + Chr(13)
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaLacsASel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaLacsASel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",ContLacsATmp.Sequencia"
        Else
            SQL = SQL + " ORDER BY ContLacsATmp.Sequencia"
        End If
        '---------------------------------------------------------
        On Error Resume Next
        TblGridContLacsA.Close
        On Error GoTo 0
        TblGridContLacsA.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridLacsA.DataSource = TblGridContLacsA
        If Not (TblGridContLacsA.EOF) Then TblGridContLacsA.MoveFirst
        '---------------------------------------------------------
        CmdLacsADisp
        '---------------------------------------------------------
        Exit Sub
    End If
    If TxtGridLacsA(0) = "" Then
        TxtGridLacsA(0).SetFocus
        Exit Sub
    End If
    '-----------------------------------------
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para as Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção"
        Exit Sub
    End If
    '-----------------------------------------
    If TxtGridLacsA(0).Text = "" Then TxtGridLacsA(0).SetFocus: Exit Sub
    If TxtGridLacsA(1).Text = "" Then TxtGridLacsA(1).SetFocus: Exit Sub
    If TxtGridLacsA(2).Text = "" Then TxtGridLacsA(2).SetFocus: Exit Sub
    If TxtGridLacsA(3).Text = "" Then TxtGridLacsA(3).SetFocus: Exit Sub
    If TxtGridLacsA(4).Text = "" Then TxtGridLacsA(4).SetFocus: Exit Sub
    If TxtGridLacsA(5).Text = "" Then TxtGridLacsA(5).SetFocus: Exit Sub
    If TxtGridLacsA(6).Text = "" Then TxtGridLacsA(6).SetFocus: Exit Sub
    '---------------- GRAVAR -----------------
    SQL = "DELETE ContLacsATmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Sequencia = " + MSqlStr(TxtGridLacsA(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO ContLacsATmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "ContLancamento" + ", " + Chr(13)
        SQL = SQL + "Data" + ", " + Chr(13)
        SQL = SQL + "Valor" + ", " + Chr(13)
        SQL = SQL + "Ae" + ", " + Chr(13)
        SQL = SQL + "Classificacao" + ", " + Chr(13)
        SQL = SQL + "Historico" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro.Text) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLacsA(0)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLacsA(1)) + ", " + Chr(13)
        SQL = SQL + MSqlDat(TxtGridLacsA(2)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridLacsA(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLacsA(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLacsA(5)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLacsA(6)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
10000
    '---------------------------------------------------------
    DisplayLacsA
    '---------------------------------------------------------
    For A = 0 To 6
        TxtGridLacsA(A) = ""
    Next A
    TxtGridLacsA(0).SetFocus
    '---------------------------------------------------------
    Calcular
End Sub
Private Sub DisplayLacsA()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " ContLacsATmp.Sequencia As " + DBGridLacsA.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " ContLacsATmp.ContLancamento As " + DBGridLacsA.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " ContLacsATmp.Data As " + DBGridLacsA.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " ContLacsATmp.Valor As " + DBGridLacsA.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " ContLacsATmp.Ae As " + DBGridLacsA.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " ContLacsATmp.Classificacao As " + DBGridLacsA.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " ContLacsATmp.Historico As " + DBGridLacsA.Columns(6).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  ContLacsATmp"
    SQL = SQL + " ORDER BY ContLacsATmp.Sequencia"
    '---------------------------------------------------------
    On Error Resume Next
    TblGridContLacsA.Close
    On Error GoTo 0
    TblGridContLacsA.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridLacsA.DataSource = TblGridContLacsA
    If Not (TblGridContLacsA.EOF) Then TblGridContLacsA.MoveLast
'***********************************************************
    CmdLacsAScroll.Min = 1
    If TblGridContLacsA.RecordCount > 2 Then
       CmdLacsAScroll.Max = TblGridContLacsA.RecordCount
    Else
       CmdLacsAScroll.Max = 2
    End If
    CmdLacsAScroll.Value = CmdLacsAScroll.Max
'***********************************************************
End Sub
Private Sub CmdLacsAFirst_Click()
    On Error Resume Next
    If Not (TblGridContLacsA.EOF) Then TblGridContLacsA.MoveFirst
    CmdLacsAFirst.SetFocus
'***********************************************************
    CmdLacsAScroll.Min = 1
    CmdLacsAScroll.Value = 1
    CmdLacsADisp
'***********************************************************
End Sub
Private Sub CmdLacsAPrevious_Click()
    On Error Resume Next
    If Not TblGridContLacsA.BOF Then TblGridContLacsA.MovePrevious
    If DBGridLacsA.Row < 0 Then TblGridContLacsA.MoveFirst
    CmdLacsAPrevious.SetFocus
'***********************************************************
    If CmdLacsAScroll.Value > CmdLacsAScroll.Min Then CmdLacsAScroll.Value = CmdLacsAScroll.Value - 1
    CmdLacsADisp
'***********************************************************
End Sub
Private Sub CmdLacsANext_Click()
    On Error Resume Next
    If Not TblGridContLacsA.EOF Then TblGridContLacsA.MoveNext
    If DBGridLacsA.Row < 0 Then TblGridContLacsA.MoveLast
    CmdLacsANext.SetFocus
'***********************************************************
    If CmdLacsAScroll.Value > CmdLacsAScroll.Min Then CmdLacsAScroll.Value = CmdLacsAScroll.Value + 1
    CmdLacsADisp
'***********************************************************
End Sub
Private Sub CmdLacsALast_Click()
    On Error Resume Next
    If Not (TblGridContLacsA.EOF) Then TblGridContLacsA.MoveLast
    CmdLacsALast.SetFocus
'***********************************************************
    CmdLacsAScroll.Min = 1
    CmdLacsAScroll.Value = CmdLacsAScroll.Max
'***********************************************************
End Sub
Private Sub CmdLacsAScroll_Scroll()
    On Error Resume Next
    If Not (TblGridContLacsA.EOF) Then TblGridContLacsA.MoveFirst
    For A = 1 To CmdLacsAScroll.Value - 1
        If Not TblGridContLacsA.EOF Then TblGridContLacsA.MoveNext
    Next A
    If DBGridLacsA.Row < 0 Then TblGridContLacsA.MoveLast
    CmdLacsADisp
End Sub
Private Sub CmdLacsADisp()
   On Error Resume Next
    ColunaLacsASel = DBGridLacsA.Columns(DBGridLacsA.SelStartCol).DataField
    CmdLacsA(2).ToolTipText = "Classificar por " + ColunaLacsASel
    On Error Resume Next
    For A = 0 To 6
        TxtGridLacsA(A) = DBGridLacsA.Columns(A)
    Next A
End Sub
Private Sub DBGridLacsA_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaLacsASel = DBGridLacsA.Columns(DBGridLacsA.SelStartCol).DataField
    CmdLacsA(2).ToolTipText = "Classificar por " + ColunaLacsASel
    On Error Resume Next
    For A = 0 To 6
        TxtGridLacsA(A) = DBGridLacsA.Columns(A)
    Next A
    TxtGridLacsA(0).SetFocus
End Sub
Private Sub TxtGridLacsA_GotFocus(Index As Integer)
    If Index = 0 Then
        TxtGridLacsA(0).ToolTipText = "Sequencial automático - Branquear para sair"
        If (TxtGridLacsA(Index).Text = "" Or Val(TxtGridLacsA(Index).Text) = 0) Then
            SQL = "SELECT Max(Sequencia) FROM ContLacsATmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons(0)) Then
                Sequencial = 1
            Else
                Sequencial = TblCons(0) + 1
            End If
            Set TblCons = Nothing
            TxtGridLacsA(0) = MFormat(Sequencial, "#####")
            '----------------------------------------------------------------------------------
            SQL = "SELECT Max(Sequencia) FROM ContLacsATmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblCons(0))) Then
                If Sequencia < TblCons(0) + 1 Then
                    Sequencia = TblCons(0) + 1
                    TxtGridLacsA(0) = MFormat(Sequencial, "#####")
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
    '----------------------------------------------------------------------------------
    If Index = 1 Then
        MensStatusBar "[F1]-Grid"
    End If
    '----------------------------------------------------------------------------------
    If Index = 5 Then
        MensStatusBar "[F1]-Grid"
    End If
    '----------------------------------------------------------------------------------
    TxtGridLacsA(Index).SelStart = 0
    TxtGridLacsA(Index).SelLength = Len(TxtGridLacsA(Index).Text)
    TxtGridLacsA(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridLacsA(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollLacsA.Value = ScrollPosicao
    FraLacsANavega.Left = -ScrollLacsA.Value
End Sub
Private Sub TxtGridLacsA_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 1 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridLacsA(Index).Text = ""
            FocoPoint = True
            Set Foco = Me.TxtGridLacsA(Index)
            FrmGridContLancamento.Show
        End If
    End If
    If Index = 5 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridLacsA(Index).Text = ""
            FocoPoint = True
            Set Foco = Me.TxtGridLacsA(Index)
            Transfer = "Classificacao"
            FrmGridContPlano.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridLacsA_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridLacsA(0).Text = "" Then TabNavegacao.Tab = TabNavegacao.Tab + 1: CmdLacsB(0).SetFocus: Exit Sub
       'If Index = 4 Then TxtGridLacsA(6).SetFocus: Exit Sub
        If Index = 6 Then
            CmdLacsA(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 4 Then
       If Not (KeyAscii = Asc("A") Or KeyAscii = Asc("E") Or KeyAscii = Asc("P") Or KeyAscii = Asc("L")) Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridLacsA_LostFocus(Index As Integer)
    Dim Masc(6) As String
    Masc(0) = "#####"                   'Sequencia
    Masc(1) = "##########"              'ContLancamento
    Masc(2) = "##/##/####"              'Data
    Masc(3) = "99999999#,##"            'Valor
    Masc(4) = ""                        'Ae
    Masc(5) = "###########-#"           'Classificacao
    Masc(6) = ""                        'Historico
    TxtGridLacsA(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridLacsA(0).Text = "" And FocoPoint = False Then
        For A = 0 To 6
            TxtGridLacsA(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridLacsA(Index).Text) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridLacsA(Index): Mascara: TxtGridLacsA(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " ContLacsATmp.Sequencia As " + DBGridLacsA.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " ContLacsATmp.ContLancamento As " + DBGridLacsA.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " ContLacsATmp.Data As " + DBGridLacsA.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " ContLacsATmp.Valor As " + DBGridLacsA.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " ContLacsATmp.Ae As " + DBGridLacsA.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " ContLacsATmp.Classificacao As " + DBGridLacsA.Columns(5).DataField + " , " + Chr(13)
            SQL = SQL + " ContLacsATmp.Historico As " + DBGridLacsA.Columns(6).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  ContLacsATmp"
            SQL = SQL + " WHERE ContLacsATmp.Sequencia = " + MSqlStr(TxtGridLacsA(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 6
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridLacsA(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridLacsA(A): Mascara: TxtGridLacsA(A) = MascRet
                        End If
                    Else
                        TxtGridLacsA(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
        If Index = 1 Then
            If TxtGridLacsA(Index) = "0000000000" Then Exit Sub
            TxtGridLacsA(Index) = TxtEmpresa + Mid(TxtGridLacsA(Index), 3)
            SQL = "SELECT * FROM ContLancamento " + Chr(13)
            SQL = SQL + "WHERE " + Chr(13)
            SQL = SQL + "Registro = " + MSqlStr(TxtGridLacsA(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                 MsgBox "Não Cadastrado", vbInformation, "Atenção"
                 TxtGridLacsA(Index).SetFocus
                 Set TblCons = Nothing
                 Exit Sub
            Else
                '*******************************************************************************************************
                Empresa = TblCons("Empresa")
                Debite = TblCons("Debite")
                Credite = TblCons("Credite")
                Data = TblCons("Data")
                Valor = TblCons("Valor")
                Historico = TblCons("Historico")
                '*******************************************************************************************************
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " Lacs,Classificacao" + Chr(13)
                SQL = SQL + " FROM ContPlano" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa)
                SQL = SQL + " AND   Redutor = " + MSqlStr(Debite)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                LacsDeb = MNull(TblCons("Lacs"))
                ClassificacaoDeb = TblCons("Classificacao")
                Set TblCons = Nothing
                '*******************************************************************************************************
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " Lacs,Classificacao" + Chr(13)
                SQL = SQL + " FROM ContPlano" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa)
                SQL = SQL + " AND   Redutor = " + MSqlStr(Credite)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                LacsCre = MNull(TblCons("Lacs"))
                ClassificacaoCre = TblCons("Classificacao")
                Set TblCons = Nothing
                '*******************************************************************************************************
                If LacsDeb = "" And LacsCre = "" Then
                   Me.Hide
                   MsgBox "Não Existe Classificacao do Lacs A" + Chr(13) + "para as Contas " + ClassificacaoDeb + " , " + ClassificacaoCre + " ...", vbInformation, "Atenção"
                   Me.Show: DoEvents
                   TxtGridLacsA(Index).SetFocus
                   Exit Sub
                End If
                '*******************************************************************************************************
                TxtGridLacsA(Index + 1) = Data
                TxtGridLacsA(Index + 2) = PFormat(Valor, "99999999#,##")
                If LacsDeb <> "" Then
                   TxtGridLacsA(Index + 4) = ClassificacaoDeb
                Else
                   TxtGridLacsA(Index + 4) = ClassificacaoCre
                End If
                TxtGridLacsA(Index + 5) = Historico
                '*******************************************************************************************************
                Set TblCons = Nothing
            End If
        End If
        If Index = 5 Then
            '*******************************************************************************************************
''            SQL = "SELECT Sequencia FROM  ContLacsATmp"
''            SQL = SQL + " WHERE Classificacao = " + MSqlStr(TxtGridLacsA(Index))
''            SQL = SQL + " AND   Sequencia <> " + MSqlStr(TxtGridLacsA(0))
''            Set TblConsSeq = AbreTabela.SqlSELECT(SQL)
''            If Not (TblConsSeq.EOF) Then
''              MsgBox "JÁ LANÇADO NA SEQUENCIA : " + TblConsSeq("Sequencia") + " ...", vbInformation, "Atenção"
''              Me.Show: DoEvents
''              TxtGridLacsA(Index).SetFocus
''              Exit Sub
''            End If
            '*******************************************************************************************************
            SQL = " SELECT Classificacao," + Chr(13)
            SQL = SQL + " Descricao,Lacs,CtaDinamicaPJ" + Chr(13)
            SQL = SQL + " FROM ContPlano" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
            SQL = SQL + " AND   (Classificacao = " + MSqlStr(TxtGridLacsA(Index)) + Chr(13)
            SQL = SQL + "        OR Redutor = " + MSqlStr(Right(TxtGridLacsA(Index), 7)) + Chr(13)
            SQL = SQL + "       )"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
               TxtGridLacsA(Index) = TblCons("Classificacao")
               Me.Hide
               If TblCons("Lacs") = TxtGridLacsA(4) Then
                  MsgBox TblCons("Descricao") + " ...", vbInformation, "Atenção"
                  Me.Show: DoEvents
                  If MNull(TblCons("CtaDinamicaPJ")) = "" Then
                        MsgBox TblCons("Descricao") + Chr(13) + " NÃO VINCULADO M350A ...", vbInformation, "Atenção"
                        Me.Show: DoEvents
                        TxtGridLacsA(Index).SetFocus
                        Exit Sub
                  End If
               Else
                  MsgBox TblCons("Descricao") + Chr(13) + " NÃO VINCULADO PARA O Lacs (A) ...", vbInformation, "Atenção"
                  Me.Show: DoEvents
                  TxtGridLacsA(Index).SetFocus
                  Exit Sub
               End If
            Else
               Me.Hide
               MsgBox "Não Cadastrado ...", vbInformation, "Atenção"
               Me.Show: DoEvents
               TxtGridLacsA(Index).SetFocus
               Exit Sub
            End If
            '*******************************************************************************************************
        End If
    End If
End Sub
'***********************************************************
'******************* LacsB ********************************
'***********************************************************
Private Sub CmdLacsB_GotFocus(Index As Integer)
    ScrollLacsB.Value = 0
    FraLacsBNavega.Left = 0
End Sub
Private Sub CmdLacsB_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdLacsB_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdLacsB(Index).SetFocus
End Sub
Private Sub CmdLacsB_Click(Index As Integer)
    If TxtRegistro = "" Then Exit Sub
    If ColunaLacsBSel = "" Then ColunaLacsBSel = "Sequencia"
    If Index = 3 Then
        SQL = "DELETE ContLacsBTmp"
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************
        SQL = " SELECT Apuracao FROM ContLalurCfg" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Apuracao = TblCons("Apuracao")
        Set TblCons = Nothing
        '***********************************************************
        If Apuracao = "M" Then DatMin = MDataPri(TxtData): DatMax = MDataUlt(TxtData)
        If Apuracao = "T" And Format(TxtData, "MM") >= "01" And Format(TxtData, "MM") <= "03" Then DatMin = "01/01/" + Format(TxtData, "YYYY"): DatMax = "31/03/" + Format(TxtData, "YYYY")
        If Apuracao = "T" And Format(TxtData, "MM") >= "04" And Format(TxtData, "MM") <= "06" Then DatMin = "01/04/" + Format(TxtData, "YYYY"): DatMax = "30/06/" + Format(TxtData, "YYYY")
        If Apuracao = "T" And Format(TxtData, "MM") >= "07" And Format(TxtData, "MM") <= "09" Then DatMin = "01/07/" + Format(TxtData, "YYYY"): DatMax = "30/09/" + Format(TxtData, "YYYY")
        If Apuracao = "T" And Format(TxtData, "MM") >= "10" And Format(TxtData, "MM") <= "12" Then DatMin = "01/10/" + Format(TxtData, "YYYY"): DatMax = "31/12/" + Format(TxtData, "YYYY")
        If Apuracao = "A" Then DatMin = "01/01/" + Format(TxtData, "YYYY"): DatMax = "31/12/" + Format(TxtData, "YYYY")
        '***********************************************************
        SQL = "SELECT Max(Sequencia) FROM ContLacsBTmp"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Sequencial = TblCons(0)
        Set TblCons = Nothing
        '***********************************************************
        SQL = "INSERT INTO ContLacsBTmp (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Sequencia," + Chr(13)
        SQL = SQL + " ContLancamento," + Chr(13)
        SQL = SQL + " Data," + Chr(13)
        SQL = SQL + " Anterior," + Chr(13)
        SQL = SQL + " Debito," + Chr(13)
        SQL = SQL + " Credito," + Chr(13)
        SQL = SQL + " Atual," + Chr(13)
        SQL = SQL + " Classificacao," + Chr(13)
        SQL = SQL + " Historico)" + Chr(13)
        SQL = SQL + "  SELECT" + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro.Text) + ", " + Chr(13)
        SQL = SQL + " LPAD((ROWNUM + " + MSqlNum(Sequencial) + ") ,5,'0') AS Sequencia," + Chr(13)
        SQL = SQL + "  Registro," + Chr(13)
        SQL = SQL + "  Data," + Chr(13)
        SQL = SQL + "  0," + Chr(13)
        SQL = SQL + "  Debito," + Chr(13)
        SQL = SQL + "  Credito," + Chr(13)
        SQL = SQL + "  0," + Chr(13)
        SQL = SQL + "  Classificacao," + Chr(13)
        SQL = SQL + "  Historico" + Chr(13)
        SQL = SQL + "  FROM (" + Chr(13)
        SQL = SQL + "        SELECT L.Registro," + Chr(13)
        SQL = SQL + "               L.Data," + Chr(13)
        SQL = SQL + "               L.Valor  AS Debito," + Chr(13)
        SQL = SQL + "               0 AS Credito," + Chr(13)
        SQL = SQL + "               P.Classificacao," + Chr(13)
        SQL = SQL + "               L.Historico" + Chr(13)
        SQL = SQL + "        FROM ContLancamento L," + Chr(13)
        SQL = SQL + "             ContPlano P" + Chr(13)
        SQL = SQL + "        WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "        AND   L.Data " + MSqlDatBt(DatMin, DatMax) + Chr(13)
        SQL = SQL + "        AND   L.Empresa = P.Empresa" + Chr(13)
        SQL = SQL + "        AND   L.Debite = P.Redutor" + Chr(13)
        SQL = SQL + "        AND   P.LacsB = 'X'" + Chr(13)
        SQL = SQL + "        UNION" + Chr(13)
        SQL = SQL + "        SELECT L.Registro," + Chr(13)
        SQL = SQL + "               L.Data," + Chr(13)
        SQL = SQL + "               0 AS Debito," + Chr(13)
        SQL = SQL + "               L.Valor AS Credito," + Chr(13)
        SQL = SQL + "               P.Classificacao," + Chr(13)
        SQL = SQL + "               L.Historico" + Chr(13)
        SQL = SQL + "        FROM ContLancamento L," + Chr(13)
        SQL = SQL + "             ContPlano P" + Chr(13)
        SQL = SQL + "        WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "        AND   L.Data " + MSqlDatBt(DatMin, DatMax) + Chr(13)
        SQL = SQL + "        AND   L.Empresa = P.Empresa" + Chr(13)
        SQL = SQL + "        AND   L.Credite = P.Redutor" + Chr(13)
        SQL = SQL + "        AND   P.LacsB = 'X'" + Chr(13)
        SQL = SQL + "       )" + Chr(13)
        SQL = SQL + " ORDER BY Data,Registro" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        GoTo 10000
    End If
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " ContLacsBTmp.Sequencia As " + DBGridLacsB.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " ContLacsBTmp.ContLancamento As " + DBGridLacsB.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " ContLacsBTmp.Data As " + DBGridLacsB.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " ContLacsBTmp.Anterior As " + DBGridLacsB.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " ContLacsBTmp.Debito As " + DBGridLacsB.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " ContLacsBTmp.Credito As " + DBGridLacsB.Columns(5).DataField + " , " + Chr(13)
        SQL = SQL + " ContLacsBTmp.Atual As " + DBGridLacsB.Columns(6).DataField + " , " + Chr(13)
        SQL = SQL + " ContLacsBTmp.Classificacao As " + DBGridLacsB.Columns(7).DataField + " , " + Chr(13)
        SQL = SQL + " ContLacsBTmp.Historico As " + DBGridLacsB.Columns(8).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " ContLacsBTmp"
        '---------------------------------------------------------
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaLacsBSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaLacsBSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",ContLacsBTmp.Sequencia"
        Else
            SQL = SQL + " ORDER BY ContLacsBTmp.Sequencia"
        End If
        '---------------------------------------------------------
        On Error Resume Next
        TblGridContLacsB.Close
        On Error GoTo 0
        TblGridContLacsB.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridLacsB.DataSource = TblGridContLacsB
        If Not (TblGridContLacsB.EOF) Then TblGridContLacsB.MoveFirst
        '---------------------------------------------------------
        CmdLacsBDisp
        '---------------------------------------------------------
        Exit Sub
    End If
    If TxtGridLacsB(0) = "" Then
        TxtGridLacsB(0).SetFocus
        Exit Sub
    End If
    '-----------------------------------------
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para as Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção"
        Exit Sub
    End If
    '-----------------------------------------
    If TxtGridLacsB(0).Text = "" Then TxtGridLacsB(0).SetFocus: Exit Sub
    If TxtGridLacsB(1).Text = "" Then TxtGridLacsB(1).SetFocus: Exit Sub
    If TxtGridLacsB(2).Text = "" Then TxtGridLacsB(2).SetFocus: Exit Sub
   'If TxtGridLacsB(3).Text = "" Then TxtGridLacsB(3).SetFocus: Exit Sub
    If TxtGridLacsB(4).Text = "" And TxtGridLacsB(5).Text = "" Then TxtGridLacsB(4).SetFocus: Exit Sub
   'If TxtGridLacsB(6).Text = "" Then TxtGridLacsB(6).SetFocus: Exit Sub
    If TxtGridLacsB(7).Text = "" Then TxtGridLacsB(7).SetFocus: Exit Sub
    If TxtGridLacsB(8).Text = "" Then TxtGridLacsB(8).SetFocus: Exit Sub
    '---------------- GRAVAR -----------------
    SQL = "DELETE ContLacsBTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Sequencia = " + MSqlStr(TxtGridLacsB(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO ContLacsBTmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "ContLancamento" + ", " + Chr(13)
        SQL = SQL + "Data" + ", " + Chr(13)
        SQL = SQL + "Anterior" + ", " + Chr(13)
        SQL = SQL + "Debito" + ", " + Chr(13)
        SQL = SQL + "Credito" + ", " + Chr(13)
        SQL = SQL + "Atual" + ", " + Chr(13)
        SQL = SQL + "Classificacao" + ", " + Chr(13)
        SQL = SQL + "Historico" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro.Text) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLacsB(0)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLacsB(1)) + ", " + Chr(13)
        SQL = SQL + MSqlDat(TxtGridLacsB(2)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridLacsB(3)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridLacsB(4)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridLacsB(5)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridLacsB(6)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLacsB(7)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLacsB(8)) + ") " + Chr(13)
         AbreTabela.SqlSELECT (SQL)
    End If
10000
    '---------------------------------------------------------
    DisplayLacsB
    '---------------------------------------------------------
    For A = 0 To 8
        TxtGridLacsB(A) = ""
    Next A
    TxtGridLacsB(0).SetFocus
    '---------------------------------------------------------
    Calcular
End Sub
Private Sub DisplayLacsB()
    '---------------------------------------------------------
    Screen.MousePointer = vbHourglass
    '---------------------------------------------------------
    Dim Anterior As Double
    Dim Atual    As Double
    '---------------------------------------------------------
    BuscarSaldo
    '---------------------------------------------------------
    Anterior = Ant - MVal(TxtPreJuizoOper)
    '---------------------------------------------------------
    SQL = "SELECT Sequencia,Debito,Credito FROM ContLacsBTmp ORDER BY Sequencia"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
          Atual = Anterior - TblCons("Debito") + TblCons("Credito")
          SQL = " UPDATE ContLacsBTmp SET" + Chr(13)
          SQL = SQL + " Anterior = " + MSqlNum(Anterior) + "," + Chr(13)
          SQL = SQL + " Atual = " + MSqlNum(Atual) + Chr(13)
          SQL = SQL + " WHERE Sequencia = " + MSqlStr(TblCons("Sequencia")) + Chr(13)
          AbreTabela.SqlSELECT (SQL)
          Anterior = Atual
          TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    '---------------------------------------------------------
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " ContLacsBTmp.Sequencia As " + DBGridLacsB.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " ContLacsBTmp.ContLancamento As " + DBGridLacsB.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " ContLacsBTmp.Data As " + DBGridLacsB.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " ContLacsBTmp.Anterior As " + DBGridLacsB.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " ContLacsBTmp.Debito As " + DBGridLacsB.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " ContLacsBTmp.Credito As " + DBGridLacsB.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " ContLacsBTmp.Atual As " + DBGridLacsB.Columns(6).DataField + " , " + Chr(13)
    SQL = SQL + " ContLacsBTmp.Classificacao As " + DBGridLacsB.Columns(7).DataField + " , " + Chr(13)
    SQL = SQL + " ContLacsBTmp.Historico As " + DBGridLacsB.Columns(8).DataField + "  " + Chr(13)
    SQL = SQL + " FROM  ContLacsBTmp" + Chr(13)
    SQL = SQL + " ORDER BY ContLacsBTmp.Sequencia"
    '---------------------------------------------------------
    On Error Resume Next
    TblGridContLacsB.Close
    On Error GoTo 0
    TblGridContLacsB.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridLacsB.DataSource = TblGridContLacsB
    If Not (TblGridContLacsB.EOF) Then TblGridContLacsB.MoveLast
'***********************************************************
    CmdLacsBScroll.Min = 1
    If TblGridContLacsB.RecordCount > 2 Then
       CmdLacsBScroll.Max = TblGridContLacsB.RecordCount
    Else
       CmdLacsBScroll.Max = 2
    End If
    CmdLacsBScroll.Value = CmdLacsBScroll.Max
'***********************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdLacsBFirst_Click()
    On Error Resume Next
    If Not (TblGridContLacsB.EOF) Then TblGridContLacsB.MoveFirst
    CmdLacsBFirst.SetFocus
'***********************************************************
    CmdLacsBScroll.Min = 1
    CmdLacsBScroll.Value = 1
    CmdLacsBDisp
'***********************************************************
End Sub
Private Sub CmdLacsBPrevious_Click()
    On Error Resume Next
    If Not TblGridContLacsB.BOF Then TblGridContLacsB.MovePrevious
    If DBGridLacsB.Row < 0 Then TblGridContLacsB.MoveFirst
    CmdLacsBPrevious.SetFocus
'***********************************************************
    If CmdLacsBScroll.Value > CmdLacsBScroll.Min Then CmdLacsBScroll.Value = CmdLacsBScroll.Value - 1
    CmdLacsBDisp
'***********************************************************
End Sub
Private Sub CmdLacsBNext_Click()
    On Error Resume Next
    If Not TblGridContLacsB.EOF Then TblGridContLacsB.MoveNext
    If DBGridLacsB.Row < 0 Then TblGridContLacsB.MoveLast
    CmdLacsBNext.SetFocus
'***********************************************************
    If CmdLacsBScroll.Value > CmdLacsBScroll.Min Then CmdLacsBScroll.Value = CmdLacsBScroll.Value + 1
    CmdLacsBDisp
'***********************************************************
End Sub
Private Sub CmdLacsBLast_Click()
    On Error Resume Next
    If Not (TblGridContLacsB.EOF) Then TblGridContLacsB.MoveLast
    CmdLacsBLast.SetFocus
'***********************************************************
    CmdLacsBScroll.Min = 1
    CmdLacsBScroll.Value = CmdLacsBScroll.Max
'***********************************************************
End Sub
Private Sub CmdLacsBScroll_Scroll()
    On Error Resume Next
    If Not (TblGridContLacsB.EOF) Then TblGridContLacsB.MoveFirst
    For A = 1 To CmdLacsBScroll.Value - 1
        If Not TblGridContLacsB.EOF Then TblGridContLacsB.MoveNext
    Next A
    If DBGridLacsB.Row < 0 Then TblGridContLacsB.MoveLast
    CmdLacsBDisp
End Sub
Private Sub CmdLacsBDisp()
   On Error Resume Next
    ColunaLacsBSel = DBGridLacsB.Columns(DBGridLacsB.SelStartCol).DataField
    CmdLacsB(2).ToolTipText = "Classificar por " + ColunaLacsBSel
    On Error Resume Next
    For A = 0 To 8
        TxtGridLacsB(A) = DBGridLacsB.Columns(A)
    Next A
End Sub
Private Sub DBGridLacsB_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaLacsBSel = DBGridLacsB.Columns(DBGridLacsB.SelStartCol).DataField
    CmdLacsB(2).ToolTipText = "Classificar por " + ColunaLacsBSel
    On Error Resume Next
    For A = 0 To 8
        TxtGridLacsB(A) = DBGridLacsB.Columns(A)
    Next A
    TxtGridLacsB(0).SetFocus
End Sub
Private Sub TxtGridLacsB_GotFocus(Index As Integer)
    If Index = 0 Then
        TxtGridLacsB(0).ToolTipText = "Sequencial automático - Branquear para sair"
        If (TxtGridLacsB(Index).Text = "" Or Val(TxtGridLacsB(Index).Text) = 0) Then
            SQL = "SELECT Max(Sequencia) FROM ContLacsBTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons(0)) Then
                Sequencial = 1
            Else
                Sequencial = TblCons(0) + 1
            End If
            Set TblCons = Nothing
            TxtGridLacsB(0) = MFormat(Sequencial, "#####")
            '----------------------------------------------------------------------------------
            SQL = "SELECT Max(Sequencia) FROM ContLacsBTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblCons(0))) Then
                If Sequencia < TblCons(0) + 1 Then
                    Sequencia = TblCons(0) + 1
                    TxtGridLacsB(0) = MFormat(Sequencial, "#####")
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
    '----------------------------------------------------------------------------------
    If Index = 1 Then
        MensStatusBar "[F1]-Grid"
    End If
    '----------------------------------------------------------------------------------
    If Index = 7 Then
        MensStatusBar "[F1]-Grid"
    End If
    '----------------------------------------------------------------------------------
    TxtGridLacsB(Index).SelStart = 0
    TxtGridLacsB(Index).SelLength = Len(TxtGridLacsB(Index).Text)
    TxtGridLacsB(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridLacsB(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollLacsB.Value = ScrollPosicao
    FraLacsBNavega.Left = -ScrollLacsB.Value
End Sub
Private Sub TxtGridLacsB_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 1 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridLacsB(Index).Text = ""
            FocoPoint = True
            Set Foco = Me.TxtGridLacsB(Index)
            FrmGridContLancamento.Show
        End If
    End If
    If Index = 7 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridLacsB(Index).Text = ""
            FocoPoint = True
            Set Foco = Me.TxtGridLacsB(Index)
            Transfer = "Classificacao"
            FrmGridContPlano.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridLacsB_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridLacsB(0).Text = "" Then TabNavegacao.Tab = TabNavegacao.Tab + 1: CmdLacsProcesso(0).SetFocus: Exit Sub
        If Index = 0 And TxtGridLacsB(0).Text = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 2 Then TxtGridLacsB(4).SetFocus: Exit Sub
        If Index = 5 Then TxtGridLacsB(7).SetFocus: Exit Sub
      
        If Index = 8 Then
            CmdLacsB(0).SetFocus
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
Private Sub TxtGridLacsB_LostFocus(Index As Integer)
    Dim Masc(10) As String
    Masc(0) = "#####"                   'Sequencia
    Masc(1) = "##########"              'ContLancamento
    Masc(2) = "##/##/####"              'Data
    Masc(3) = "99999999#,##"            'Anterior
    Masc(4) = "99999999#.##"            'Debito
    Masc(5) = "99999999#.##"            'Credito
    Masc(6) = "99999999#.##"            'Atual
    Masc(7) = "###########-#"           'Classificacao
    Masc(8) = ""                        'Historico
    TxtGridLacsB(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridLacsB(0).Text = "" And FocoPoint = False Then
        For A = 0 To 8
            TxtGridLacsB(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridLacsB(Index).Text) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridLacsB(Index): Mascara: TxtGridLacsB(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " ContLacsBTmp.Sequencia As " + DBGridLacsB.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " ContLacsBTmp.ContLancamento As " + DBGridLacsB.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " ContLacsBTmp.Data As " + DBGridLacsB.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " ContLacsBTmp.Anterior As " + DBGridLacsB.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " ContLacsBTmp.Debito As " + DBGridLacsB.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " ContLacsBTmp.Credito As " + DBGridLacsB.Columns(5).DataField + " , " + Chr(13)
            SQL = SQL + " ContLacsBTmp.Atual As " + DBGridLacsB.Columns(6).DataField + " , " + Chr(13)
            SQL = SQL + " ContLacsBTmp.Classificacao As " + DBGridLacsB.Columns(7).DataField + " , " + Chr(13)
            SQL = SQL + " ContLacsBTmp.Historico As " + DBGridLacsB.Columns(8).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " ContLacsBTmp"
            SQL = SQL + " WHERE ContLacsBTmp.Sequencia = " + MSqlStr(TxtGridLacsB(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 8
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridLacsB(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridLacsB(A): Mascara: TxtGridLacsB(A) = MascRet
                        End If
                    Else
                        TxtGridLacsB(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
        If Index = 1 Then
            If TxtGridLacsB(Index) = "0000000000" Then Exit Sub
            TxtGridLacsB(Index) = TxtEmpresa + Mid(TxtGridLacsB(Index), 3)
            SQL = "SELECT * FROM ContLancamento " + Chr(13)
            SQL = SQL + "WHERE " + Chr(13)
            SQL = SQL + "Registro = " + MSqlStr(TxtGridLacsB(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                 MsgBox "Não Cadastrado", vbInformation, "Atenção"
                 TxtGridLacsB(Index).SetFocus
                 Set TblCons = Nothing
                 Exit Sub
            Else
                '*******************************************************************************************************
                Empresa = TblCons("Empresa")
                Debite = TblCons("Debite")
                Credite = TblCons("Credite")
                Data = TblCons("Data")
                Valor = TblCons("Valor")
                Historico = TblCons("Historico")
                '*******************************************************************************************************
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " LacsB,Classificacao" + Chr(13)
                SQL = SQL + " FROM ContPlano" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa)
                SQL = SQL + " AND   Redutor = " + MSqlStr(Debite)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                LacsDeb = MNull(TblCons("LacsB"))
                ClassificacaoDeb = TblCons("Classificacao")
                Set TblCons = Nothing
                '*******************************************************************************************************
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " LacsB,Classificacao" + Chr(13)
                SQL = SQL + " FROM ContPlano" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa)
                SQL = SQL + " AND   Redutor = " + MSqlStr(Credite)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                LacsCre = MNull(TblCons("LacsB"))
                ClassificacaoCre = TblCons("Classificacao")
                Set TblCons = Nothing
                '*******************************************************************************************************
                If LacsDeb = "" And LacsCre = "" Then
                   Me.Hide
                   MsgBox "Não Existe Classificacao do Lacs B" + Chr(13) + "para as Contas " + ClassificacaoDeb + " , " + ClassificacaoCre + " ...", vbInformation, "Atenção"
                   Me.Show: DoEvents
                   TxtGridLacsB(Index).SetFocus
                   Exit Sub
                End If
                '*******************************************************************************************************
                TxtGridLacsB(Index + 1) = Data
                If LacsDeb <> "" Then
                   TxtGridLacsB(Index + 3) = PFormat(Valor, "99999999#,##")
                   TxtGridLacsB(Index + 6) = ClassificacaoDeb
                Else
                   TxtGridLacsB(Index + 4) = PFormat(Valor, "99999999#,##")
                   TxtGridLacsB(Index + 6) = ClassificacaoCre
                End If
                TxtGridLacsB(Index + 7) = Historico
                '*******************************************************************************************************
                Set TblCons = Nothing
            End If
        End If
        If Index = 7 Then
            '*******************************************************************************************************
            SQL = " SELECT Classificacao," + Chr(13)
            SQL = SQL + " Descricao,LacsB" + Chr(13)
            SQL = SQL + " FROM ContPlano" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtEmpresa)
            SQL = SQL + " AND   (Classificacao = " + MSqlStr(TxtGridLacsB(Index)) + Chr(13)
            SQL = SQL + "        OR Redutor = " + MSqlStr(Right(TxtGridLacsB(Index), 7)) + Chr(13)
            SQL = SQL + "       )"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
               TxtGridLacsB(Index) = TblCons("Classificacao")
               Me.Hide
               If MNull(TblCons("LacsB")) = "X" Then
                  MsgBox TblCons("Descricao") + " ...", vbInformation, "Atenção"
                  Me.Show: DoEvents
               Else
                  MsgBox TblCons("Descricao") + Chr(13) + " NÃO VINCULADO PARA O Lacs (B) ...", vbInformation, "Atenção"
                  Me.Show: DoEvents
                 'TxtGridLacsB(Index).SetFocus
                 'Exit Sub
               End If
            Else
               Me.Hide
               MsgBox "Não Cadastrado ...", vbInformation, "Atenção"
               Me.Show: DoEvents
              'TxtGridLacsB(Index).SetFocus
              'Exit Sub
            End If
            '*******************************************************************************************************
        End If
    End If
End Sub
'***********************************************************
'******************* LacsProcesso *************************
'***********************************************************
Private Sub CmdLacsProcesso_GotFocus(Index As Integer)
    ScrollLacsProcesso.Value = 0
    FraLacsProcessoNavega.Left = 0
End Sub
Private Sub CmdLacsProcesso_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdLacsProcesso_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdLacsProcesso(Index).SetFocus
End Sub
Private Sub CmdLacsProcesso_Click(Index As Integer)
    If TxtRegistro = "" Then Exit Sub
    If ColunaLacsProcessoSel = "" Then ColunaLacsProcessoSel = "Sequencia"
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " ContLacsProcessoTmp.Sequencia As " + DBGridLacsProcesso.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " ContLacsProcessoTmp.Tipo As " + DBGridLacsProcesso.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " ContLacsProcessoTmp.Data As " + DBGridLacsProcesso.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " ContLacsProcessoTmp.Processo As " + DBGridLacsProcesso.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " ContLacsProcessoTmp.AB As " + DBGridLacsProcesso.Columns(4).DataField + "   " + Chr(13)
        SQL = SQL + " FROM ContLacsProcessoTmp"
        '---------------------------------------------------------
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaLacsProcessoSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaLacsProcessoSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",ContLacsProcessoTmp.Sequencia"
        Else
            SQL = SQL + " ORDER BY ContLacsProcessoTmp.Sequencia"
        End If
        '---------------------------------------------------------
        On Error Resume Next
        TblGridContLacsProcesso.Close
        On Error GoTo 0
        TblGridContLacsProcesso.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridLacsProcesso.DataSource = TblGridContLacsProcesso
        If Not (TblGridContLacsProcesso.EOF) Then TblGridContLacsProcesso.MoveFirst
        '---------------------------------------------------------
        CmdLacsProcessoDisp
        '---------------------------------------------------------
        Exit Sub
    End If
    If TxtGridLacsProcesso(0) = "" Then
        TxtGridLacsProcesso(0).SetFocus
        Exit Sub
    End If
    '-----------------------------------------
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para as Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção"
        Exit Sub
    End If
    '-----------------------------------------
    If TxtGridLacsProcesso(0).Text = "" Then TxtGridLacsProcesso(0).SetFocus: Exit Sub
    If TxtGridLacsProcesso(1).Text = "" Then TxtGridLacsProcesso(1).SetFocus: Exit Sub
    If TxtGridLacsProcesso(2).Text = "" Then TxtGridLacsProcesso(2).SetFocus: Exit Sub
    If TxtGridLacsProcesso(3).Text = "" Then TxtGridLacsProcesso(3).SetFocus: Exit Sub
    If TxtGridLacsProcesso(4).Text = "" Then TxtGridLacsProcesso(4).SetFocus: Exit Sub
    '---------------- GRAVAR -----------------
    SQL = "DELETE ContLacsProcessoTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Sequencia = " + MSqlStr(TxtGridLacsProcesso(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO ContLacsProcessoTmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "Tipo" + ", " + Chr(13)
        SQL = SQL + "Data" + ", " + Chr(13)
        SQL = SQL + "Processo" + ", " + Chr(13)
        SQL = SQL + "AB" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro.Text) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLacsProcesso(0)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLacsProcesso(1)) + ", " + Chr(13)
        SQL = SQL + MSqlDat(TxtGridLacsProcesso(2)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLacsProcesso(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLacsProcesso(4)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '---------------------------------------------------------
    DisplayLacsProcesso
    '---------------------------------------------------------
    For A = 0 To 4
        TxtGridLacsProcesso(A) = ""
    Next A
    TxtGridLacsProcesso(0).SetFocus
End Sub
Private Sub DisplayLacsProcesso()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " ContLacsProcessoTmp.Sequencia As " + DBGridLacsProcesso.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " ContLacsProcessoTmp.Tipo As " + DBGridLacsProcesso.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " ContLacsProcessoTmp.Data As " + DBGridLacsProcesso.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " ContLacsProcessoTmp.Processo As " + DBGridLacsProcesso.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " ContLacsProcessoTmp.AB As " + DBGridLacsProcesso.Columns(4).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  ContLacsProcessoTmp"
    SQL = SQL + " ORDER BY ContLacsProcessoTmp.Sequencia"
    '---------------------------------------------------------
    On Error Resume Next
    TblGridContLacsProcesso.Close
    On Error GoTo 0
    TblGridContLacsProcesso.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridLacsProcesso.DataSource = TblGridContLacsProcesso
    If Not (TblGridContLacsProcesso.EOF) Then TblGridContLacsProcesso.MoveLast
'***********************************************************
    CmdLacsProcessoScroll.Min = 1
    If TblGridContLacsProcesso.RecordCount > 2 Then
       CmdLacsProcessoScroll.Max = TblGridContLacsProcesso.RecordCount
    Else
       CmdLacsProcessoScroll.Max = 2
    End If
    CmdLacsProcessoScroll.Value = CmdLacsProcessoScroll.Max
'***********************************************************
End Sub
Private Sub CmdLacsProcessoFirst_Click()
    On Error Resume Next
    If Not (TblGridContLacsProcesso.EOF) Then TblGridContLacsProcesso.MoveFirst
    CmdLacsProcessoFirst.SetFocus
'***********************************************************
    CmdLacsProcessoScroll.Min = 1
    CmdLacsProcessoScroll.Value = 1
    CmdLacsProcessoDisp
'***********************************************************
End Sub
Private Sub CmdLacsProcessoPrevious_Click()
    On Error Resume Next
    If Not TblGridContLacsProcesso.BOF Then TblGridContLacsProcesso.MovePrevious
    If DBGridLacsProcesso.Row < 0 Then TblGridContLacsProcesso.MoveFirst
    CmdLacsProcessoPrevious.SetFocus
'***********************************************************
    If CmdLacsProcessoScroll.Value > CmdLacsProcessoScroll.Min Then CmdLacsProcessoScroll.Value = CmdLacsProcessoScroll.Value - 1
    CmdLacsProcessoDisp
'***********************************************************
End Sub
Private Sub CmdLacsProcessoNext_Click()
    On Error Resume Next
    If Not TblGridContLacsProcesso.EOF Then TblGridContLacsProcesso.MoveNext
    If DBGridLacsProcesso.Row < 0 Then TblGridContLacsProcesso.MoveLast
    CmdLacsProcessoNext.SetFocus
'***********************************************************
    If CmdLacsProcessoScroll.Value > CmdLacsProcessoScroll.Min Then CmdLacsProcessoScroll.Value = CmdLacsProcessoScroll.Value + 1
    CmdLacsProcessoDisp
'***********************************************************
End Sub
Private Sub CmdLacsProcessoLast_Click()
    On Error Resume Next
    If Not (TblGridContLacsProcesso.EOF) Then TblGridContLacsProcesso.MoveLast
    CmdLacsProcessoLast.SetFocus
'***********************************************************
    CmdLacsProcessoScroll.Min = 1
    CmdLacsProcessoScroll.Value = CmdLacsProcessoScroll.Max
'***********************************************************
End Sub
Private Sub CmdLacsProcessoScroll_Scroll()
    On Error Resume Next
    If Not (TblGridContLacsProcesso.EOF) Then TblGridContLacsProcesso.MoveFirst
    For A = 1 To CmdLacsProcessoScroll.Value - 1
        If Not TblGridContLacsProcesso.EOF Then TblGridContLacsProcesso.MoveNext
    Next A
    If DBGridLacsProcesso.Row < 0 Then TblGridContLacsProcesso.MoveLast
    CmdLacsProcessoDisp
End Sub
Private Sub CmdLacsProcessoDisp()
   On Error Resume Next
    ColunaLacsProcessoSel = DBGridLacsProcesso.Columns(DBGridLacsProcesso.SelStartCol).DataField
    CmdLacsProcesso(2).ToolTipText = "Classificar por " + ColunaLacsProcessoSel
    On Error Resume Next
    For A = 0 To 4
        TxtGridLacsProcesso(A) = DBGridLacsProcesso.Columns(A)
    Next A
End Sub
Private Sub DBGridLacsProcesso_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaLacsProcessoSel = DBGridLacsProcesso.Columns(DBGridLacsProcesso.SelStartCol).DataField
    CmdLacsProcesso(2).ToolTipText = "Classificar por " + ColunaLacsProcessoSel
    On Error Resume Next
    For A = 0 To 4
        TxtGridLacsProcesso(A) = DBGridLacsProcesso.Columns(A)
    Next A
    TxtGridLacsProcesso(0).SetFocus
End Sub
Private Sub TxtGridLacsProcesso_GotFocus(Index As Integer)
    If Index = 0 Then
        TxtGridLacsProcesso(0).ToolTipText = "Sequencial automático - Branquear para sair"
        If (TxtGridLacsProcesso(Index).Text = "" Or Val(TxtGridLacsProcesso(Index).Text) = 0) Then
            SQL = "SELECT Max(Sequencia) FROM ContLacsProcessoTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons(0)) Then
                Sequencial = 1
            Else
                Sequencial = TblCons(0) + 1
            End If
            Set TblCons = Nothing
            TxtGridLacsProcesso(0) = MFormat(Sequencial, "#####")
            '----------------------------------------------------------------------------------
            SQL = "SELECT Max(Sequencia) FROM ContLacsProcessoTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblCons(0))) Then
                If Sequencia < TblCons(0) + 1 Then
                    Sequencia = TblCons(0) + 1
                    TxtGridLacsProcesso(0) = MFormat(Sequencial, "#####")
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
    '----------------------------------------------------------------------------------
    If Index = 2 Then
        If (TxtGridLacsProcesso(Index).Text = "" Or Val(TxtGridLacsProcesso(Index).Text) = 0) Then
            TxtGridLacsProcesso(Index).Text = CStr(TblWorkEmp("Data"))
        End If
    End If
    '---------------------------------------------------------
    TxtGridLacsProcesso(Index).SelStart = 0
    TxtGridLacsProcesso(Index).SelLength = Len(TxtGridLacsProcesso(Index).Text)
    TxtGridLacsProcesso(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridLacsProcesso(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollLacsProcesso.Value = ScrollPosicao
    FraLacsProcessoNavega.Left = -ScrollLacsProcesso.Value
End Sub
Private Sub TxtGridLacsProcesso_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridLacsProcesso_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridLacsProcesso(0).Text = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 4 Then
            CmdLacsProcesso(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
   If Index = 1 Then
       If KeyAscii < Asc("1") Or KeyAscii > Asc("2") Then KeyAscii = 0: Exit Sub
   End If
   If Index = 2 Then
       If KeyAscii = Asc("/") Then Exit Sub
       If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
   End If
   If Index = 4 Then
       If Not (KeyAscii = Asc("A") Or KeyAscii = Asc("B")) Then KeyAscii = 0: Exit Sub
   End If
End Sub
Private Sub TxtGridLacsProcesso_LostFocus(Index As Integer)
    Dim Masc(4) As String
    Masc(0) = "#####"                   'Sequencia
    Masc(1) = "#"                       'Tipo
    Masc(2) = "##/##/####"              'Data
    Masc(3) = ""                        'Processo
    Masc(4) = ""                        'AB
    TxtGridLacsProcesso(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridLacsProcesso(0).Text = "" And FocoPoint = False Then
        For A = 0 To 4
            TxtGridLacsProcesso(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridLacsProcesso(Index).Text) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridLacsProcesso(Index): Mascara: TxtGridLacsProcesso(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " ContLacsProcessoTmp.Sequencia As " + DBGridLacsProcesso.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " ContLacsProcessoTmp.Tipo As " + DBGridLacsProcesso.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " ContLacsProcessoTmp.Data As " + DBGridLacsProcesso.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " ContLacsProcessoTmp.Processo As " + DBGridLacsProcesso.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " ContLacsProcessoTmp.AB As " + DBGridLacsProcesso.Columns(4).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  ContLacsProcessoTmp"
            SQL = SQL + " WHERE ContLacsProcessoTmp.Sequencia = " + MSqlStr(TxtGridLacsProcesso(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 4
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridLacsProcesso(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridLacsProcesso(A): Mascara: TxtGridLacsProcesso(A) = MascRet
                        End If
                    Else
                        TxtGridLacsProcesso(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
    End If
End Sub
'***********************************************************
'******************* IR ************************************
'***********************************************************
Private Sub CmdIR_GotFocus(Index As Integer)
    ScrollIr.Value = 0
    FraIrNavega.Left = 0
End Sub
Private Sub CmdIR_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdIR_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdIr(Index).SetFocus
End Sub
Private Sub CmdIR_Click(Index As Integer)
    If TxtRegistro = "" Then Exit Sub
    If ColunaIRSel = "" Then ColunaIRSel = "Codigo"
        '---------------------------------------------------------
    If Index = 0 And MNull(TxtGridIr(0)) = "" Then
       TxtGridIr(0).SetFocus
       Exit Sub
    End If
    '---------------------------------------------------------
    If Index = 0 Or Index = 1 Then
        CalculoOk = True
    End If
    '---------------------------------------------------------
    If Index = 3 Then
        CalculoOk = False
    End If
    '---------------------------------------------------------
    If Index = 3 Then
        SQL = "SELECT Ind_Aliq_Csll FROM ContSpedEcf" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtEmpresa)
        Set TblContSpedEcf = AbreTabela.SqlSELECT(SQL)
        Ind_Aliq = TblContSpedEcf("Ind_Aliq_Csll")
        If Ind_Aliq = "1" Then Aliq = 9
        If Ind_Aliq = "2" Then Aliq = 17
        If Ind_Aliq = "3" Then Aliq = 20
        Set TblContSpedEcf = Nothing
        '-----------------------------------------------------
        SQL = "DELETE ContLacsIRTmp"
        AbreTabela.SqlSELECT (SQL)
        '-----------------------------------------------------
        SQL = "INSERT INTO ContLacsIRTmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Codigo" + ", " + Chr(13)
        SQL = SQL + "Valor" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
        SQL = SQL + MSqlStr("1") + ", " + Chr(13)
        SQL = SQL + MSqlNum(Round(MVal(TxtLucroreal) * Aliq / 100, 2)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '-----------------------------------------------------
        DisplayIR
        '-----------------------------------------------------
        For A = 0 To 2
            TxtGridIr(A) = ""
        Next A
        TxtGridIr(0).SetFocus
        Exit Sub
    End If
    '-------------------------------------------------------------
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " ContLacsIRTmp.Codigo As " + DBGridIr.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " ContSpedTabDinamicaLacsIr.Descricao As " + DBGridIr.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " ContLacsIRTmp.Valor As " + DBGridIr.Columns(2).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " ContLacsIRTmp" + " ," + Chr(13)
        SQL = SQL + " ContSpedTabDinamicaLacsIr" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " ContLacsIRTmp.Codigo = ContSpedTabDinamicaLacsIr.Codigo " + Chr(13)
        '---------------------------------------------------------
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaIRSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaIRSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",ContLacsIRTmp.Codigo"
        Else
            SQL = SQL + " ORDER BY ContLacsIRTmp.Codigo"
        End If
        '---------------------------------------------------------
        On Error Resume Next
        TblGridContLacsIR.Close
        On Error GoTo 0
        TblGridContLacsIR.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridIr.DataSource = TblGridContLacsIR
        If Not (TblGridContLacsIR.EOF) Then TblGridContLacsIR.MoveFirst
        '---------------------------------------------------------
        CmdIRDisp
        '---------------------------------------------------------
        Exit Sub
    End If
    If TxtGridIr(0) = "" Then
        TxtGridIr(0).SetFocus
        Exit Sub
    End If
    '-----------------------------------------
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para as Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção"
        Exit Sub
    End If
    '-----------------------------------------
    If TxtGridIr(0).Text = "" Then TxtGridIr(0).SetFocus: Exit Sub
    If TxtGridIr(1).Text = "" Then TxtGridIr(1).SetFocus: Exit Sub
    If TxtGridIr(2).Text = "" Then TxtGridIr(2).SetFocus: Exit Sub
    '---------------- GRAVAR -----------------
    SQL = "DELETE ContLacsIRTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Codigo = " + MSqlStr(TxtGridIr(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO ContLacsIRTmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Codigo" + ", " + Chr(13)
        SQL = SQL + "Valor" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro.Text) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridIr(0)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridIr(2)) + ") " + Chr(13)
         AbreTabela.SqlSELECT (SQL)
    End If
    '---------------------------------------------------------
    DisplayIR
    '---------------------------------------------------------
    For A = 0 To 2
        TxtGridIr(A) = ""
    Next A
    TxtGridIr(0).SetFocus
End Sub
Private Sub DisplayIR()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " ContLacsIRTmp.Codigo As " + DBGridIr.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " ContSpedTabDinamicaLacsIr.Descricao As " + DBGridIr.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " ContLacsIRTmp.Valor As " + DBGridIr.Columns(2).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " ContLacsIRTmp" + " ," + Chr(13)
    SQL = SQL + " ContSpedTabDinamicaLacsIr" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContLacsIRTmp.Codigo = ContSpedTabDinamicaLacsIr.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY ContLacsIRTmp.Codigo"
    '---------------------------------------------------------
    On Error Resume Next
    TblGridContLacsIR.Close
    On Error GoTo 0
    TblGridContLacsIR.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridIr.DataSource = TblGridContLacsIR
    If Not (TblGridContLacsIR.EOF) Then TblGridContLacsIR.MoveLast
'***********************************************************
    CmdIrScroll.Min = 1
    If TblGridContLacsIR.RecordCount > 2 Then
       CmdIrScroll.Max = TblGridContLacsIR.RecordCount
    Else
       CmdIrScroll.Max = 2
    End If
    CmdIrScroll.Value = CmdIrScroll.Max
'***********************************************************
End Sub
Private Sub CmdIRFirst_Click()
    On Error Resume Next
    If Not (TblGridContLacsIR.EOF) Then TblGridContLacsIR.MoveFirst
    CmdIrFirst.SetFocus
'***********************************************************
    CmdIrScroll.Min = 1
    CmdIrScroll.Value = 1
    CmdIRDisp
'***********************************************************
End Sub
Private Sub CmdIRPrevious_Click()
    On Error Resume Next
    If Not TblGridContLacsIR.BOF Then TblGridContLacsIR.MovePrevious
    If DBGridIr.Row < 0 Then TblGridContLacsIR.MoveFirst
    CmdIrPrevious.SetFocus
'***********************************************************
    If CmdIrScroll.Value > CmdIrScroll.Min Then CmdIrScroll.Value = CmdIrScroll.Value - 1
    CmdIRDisp
'***********************************************************
End Sub
Private Sub CmdIRNext_Click()
    On Error Resume Next
    If Not TblGridContLacsIR.EOF Then TblGridContLacsIR.MoveNext
    If DBGridIr.Row < 0 Then TblGridContLacsIR.MoveLast
    CmdIrNext.SetFocus
'***********************************************************
    If CmdIrScroll.Value > CmdIrScroll.Min Then CmdIrScroll.Value = CmdIrScroll.Value + 1
    CmdIRDisp
'***********************************************************
End Sub
Private Sub CmdIRLast_Click()
    On Error Resume Next
    If Not (TblGridContLacsIR.EOF) Then TblGridContLacsIR.MoveLast
    CmdIrLast.SetFocus
'***********************************************************
    CmdIrScroll.Min = 1
    CmdIrScroll.Value = CmdIrScroll.Max
'***********************************************************
End Sub
Private Sub CmdIRScroll_Scroll()
    On Error Resume Next
    If Not (TblGridContLacsIR.EOF) Then TblGridContLacsIR.MoveFirst
    For A = 1 To CmdIrScroll.Value - 1
        If Not TblGridContLacsIR.EOF Then TblGridContLacsIR.MoveNext
    Next A
    If DBGridIr.Row < 0 Then TblGridContLacsIR.MoveLast
    CmdIRDisp
End Sub
Private Sub CmdIRDisp()
   On Error Resume Next
    ColunaIRSel = DBGridIr.Columns(DBGridIr.SelStartCol).DataField
    CmdIr(2).ToolTipText = "Classificar por " + ColunaIRSel
    On Error Resume Next
    For A = 0 To 2
        TxtGridIr(A) = DBGridIr.Columns(A)
    Next A
End Sub
Private Sub DBGridIR_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaIRSel = DBGridIr.Columns(DBGridIr.SelStartCol).DataField
    CmdIr(2).ToolTipText = "Classificar por " + ColunaIRSel
    On Error Resume Next
    For A = 0 To 2
        TxtGridIr(A) = DBGridIr.Columns(A)
    Next A
    TxtGridIr(0).SetFocus
End Sub
Private Sub TxtGridIR_GotFocus(Index As Integer)
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    '---------------------------------------------------------
    TxtGridIr(Index).SelStart = 0
    TxtGridIr(Index).SelLength = Len(TxtGridIr(Index).Text)
    TxtGridIr(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridIr(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollIr.Value = ScrollPosicao
    FraIrNavega.Left = -ScrollIr.Value
End Sub
Private Sub TxtGridIR_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridIr(Index).Text = ""
            FocoPoint = True
            Set Foco = Me.TxtGridIr(Index)
            FrmGridContSpedTabDinamicaLacsIR.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridIR_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridIr(0).Text = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 0 Then TxtGridIr(2).SetFocus: Exit Sub
        If Index = 2 Then
            CmdIr(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 2 Then
       If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
       If KeyAscii = Asc(",") Then Exit Sub
       If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridIR_LostFocus(Index As Integer)
    Dim Masc(2) As String
    Masc(0) = ""                        'Codigo
    Masc(1) = ""                        'Descricao
    Masc(2) = "999999999999#,##"        'Valor
    TxtGridIr(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridIr(0).Text = "" And FocoPoint = False Then
        For A = 0 To 2
            TxtGridIr(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridIr(Index).Text) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridIr(Index): Mascara: TxtGridIr(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " ContLacsIRTmp.Codigo As " + DBGridIr.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " ContSpedTabDinamicaLacsIr.Descricao As " + DBGridIr.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " ContLacsIRTmp.Valor As " + DBGridIr.Columns(2).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " ContLacsIRTmp" + " ," + Chr(13)
            SQL = SQL + " ContSpedTabDinamicaLacsIr" + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " ContLacsIRTmp.Codigo = ContSpedTabDinamicaLacsIr.Codigo " + Chr(13)
            SQL = SQL + " AND  ContLacsIRTmp.Codigo = " + MSqlStr(TxtGridIr(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 2
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridIr(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridIr(A): Mascara: TxtGridIr(A) = MascRet
                        End If
                    Else
                        TxtGridIr(A) = ""
                    End If
                Next A
            Else
                Set TblCons = Nothing
                SQL = "SELECT * From ContSpedTabDinamicaLacsIr " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Codigo = " + MSqlStr(TxtGridIr(Index))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                     MsgBox "Não Cadastrado", vbInformation, "Atenção"
                     TxtGridIr(Index).SetFocus
                     Set TblCons = Nothing
                     Exit Sub
                Else
                    TxtGridIr(Index + 1) = TblCons("Descricao")
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub



