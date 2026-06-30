VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmContCusRateio 
   Caption         =   "Cadastro de Cadastro de Formas de  Rateio"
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
   Icon            =   "FrmContCusRateio.frx":0000
   LinkTopic       =   "Form1"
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
         Height          =   4065
         Left            =   60
         TabIndex        =   1
         Top             =   270
         Width           =   11205
         _ExtentX        =   19764
         _ExtentY        =   7170
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         TabCaption(0)   =   "Cadastro"
         TabPicture(0)   =   "FrmContCusRateio.frx":08CA
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "LblCodigo"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "LblEmpresa"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "LblEmpresaDescricao"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "LblNome"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "LblObservacao"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "Image1"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "LblCriterio"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "LblCriterioDescricao"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "LblGrupo"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "LblGrupoDescricao"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "TxtCodigo"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "TxtEmpresa"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "TxtNome"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "TxtObservacao"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "TxtCriterio"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).Control(15)=   "TxtGrupo"
         Tab(0).Control(15).Enabled=   0   'False
         Tab(0).ControlCount=   16
         TabCaption(1)   =   "Percentuais de Rateio"
         TabPicture(1)   =   "FrmContCusRateio.frx":08E6
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FraItemPrincipal"
         Tab(1).Control(1)=   "LblTotal"
         Tab(1).Control(2)=   "Label1"
         Tab(1).ControlCount=   3
         Begin VB.TextBox TxtGrupo 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1500
            MaxLength       =   4
            TabIndex        =   10
            Tag             =   "0"
            Top             =   2100
            Width           =   800
         End
         Begin VB.TextBox TxtCriterio 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1500
            MaxLength       =   4
            TabIndex        =   7
            Tag             =   "0"
            Top             =   1750
            Width           =   800
         End
         Begin VB.Frame FraItemPrincipal 
            Caption         =   "FraItemPrincipal"
            Height          =   3105
            Left            =   -74600
            TabIndex        =   14
            Top             =   400
            Width           =   10500
            Begin VB.Frame FraItem 
               Caption         =   "FraItem"
               Height          =   2800
               Left            =   100
               TabIndex        =   15
               Top             =   150
               Width           =   10300
               Begin VB.HScrollBar ScrollItem 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2700
                  Max             =   6010
                  SmallChange     =   600
                  TabIndex        =   20
                  Top             =   2340
                  Width           =   7400
               End
               Begin VB.Frame FraItemBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   16
                  Top             =   2300
                  Width           =   1300
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   0
                     Left            =   30
                     TabIndex        =   17
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmContCusRateio.frx":0902
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   18
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmContCusRateio.frx":0C1C
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   19
                     ToolTipText     =   "Classificar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmContCusRateio.frx":0D76
                  End
               End
               Begin VB.Frame FraItemBase 
                  Caption         =   "FraItemBase"
                  Height          =   2100
                  Left            =   680
                  TabIndex        =   21
                  Top             =   120
                  Width           =   9500
                  Begin VB.Frame FraItemNavega 
                     Caption         =   "FraItemNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   22
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridItem 
                        Bindings        =   "FrmContCusRateio.frx":1310
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   23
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
                           DataField       =   "CCusto"
                           Caption         =   "C.Custo"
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
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column01 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   4064,882
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   900,284
                           EndProperty
                        EndProperty
                     End
                  End
                  Begin VB.Frame FraItemDados 
                     Caption         =   "                                                                                           FraItemDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   24
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   930
                        TabIndex        =   27
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   645
                        Locked          =   -1  'True
                        TabIndex        =   26
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        TabIndex        =   25
                        Top             =   0
                        Width           =   280
                     End
                  End
               End
               Begin VB.CommandButton CmdItemFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmContCusRateio.frx":1328
                  Style           =   1  'Graphical
                  TabIndex        =   28
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmContCusRateio.frx":1BF2
                  Style           =   1  'Graphical
                  TabIndex        =   29
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmContCusRateio.frx":24BC
                  Style           =   1  'Graphical
                  TabIndex        =   30
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmContCusRateio.frx":2D86
                  Style           =   1  'Graphical
                  TabIndex        =   31
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin MSComctlLib.Slider CmdItemScroll 
                  Height          =   1335
                  Left            =   450
                  TabIndex        =   32
                  Top             =   420
                  Width           =   285
                  _ExtentX        =   503
                  _ExtentY        =   2355
                  _Version        =   393216
                  OLEDropMode     =   1
                  Orientation     =   1
                  TickStyle       =   3
               End
               Begin Threed.SSCommand CmdGerarRateio 
                  Height          =   465
                  Left            =   120
                  TabIndex        =   50
                  ToolTipText     =   "Calcular Vallor Proporcional"
                  Top             =   2220
                  Width           =   345
                  _Version        =   65536
                  _ExtentX        =   609
                  _ExtentY        =   820
                  _StockProps     =   78
                  AutoSize        =   1
                  Picture         =   "FrmContCusRateio.frx":3650
               End
            End
         End
         Begin VB.TextBox TxtObservacao 
            Height          =   1305
            Left            =   1500
            MaxLength       =   255
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   13
            Top             =   2450
            Width           =   6900
         End
         Begin VB.TextBox TxtNome 
            Height          =   315
            Left            =   1500
            MaxLength       =   50
            TabIndex        =   5
            Top             =   1400
            Width           =   6880
         End
         Begin VB.TextBox TxtEmpresa 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2980
            MaxLength       =   2
            TabIndex        =   48
            Top             =   1050
            Width           =   420
         End
         Begin VB.TextBox TxtCodigo 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1500
            MaxLength       =   5
            TabIndex        =   3
            Top             =   1050
            Width           =   620
         End
         Begin VB.Label LblGrupoDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2330
            TabIndex        =   11
            Tag             =   "0"
            Top             =   2100
            Width           =   6055
            WordWrap        =   -1  'True
         End
         Begin VB.Label LblGrupo 
            AutoSize        =   -1  'True
            Caption         =   "&Grupo :"
            Height          =   210
            Left            =   300
            TabIndex        =   9
            Top             =   2100
            Width           =   540
         End
         Begin VB.Label LblCriterioDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2330
            TabIndex        =   8
            Tag             =   "0"
            Top             =   1750
            Width           =   6055
         End
         Begin VB.Label LblCriterio 
            AutoSize        =   -1  'True
            Caption         =   "&Critério :"
            Height          =   210
            Left            =   300
            TabIndex        =   6
            Top             =   1750
            Width           =   600
         End
         Begin VB.Label LblTotal 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,000"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   -66390
            TabIndex        =   46
            Top             =   3570
            Width           =   2295
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "TOTAL :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   -67110
            TabIndex        =   45
            Top             =   3660
            Width           =   645
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   2505
            Left            =   8490
            Picture         =   "FrmContCusRateio.frx":396A
            Stretch         =   -1  'True
            Top             =   1100
            Width           =   2175
         End
         Begin VB.Label LblObservacao 
            AutoSize        =   -1  'True
            Caption         =   "&Observação :"
            Height          =   210
            Left            =   300
            TabIndex        =   12
            Top             =   2450
            Width           =   990
         End
         Begin VB.Label LblNome 
            AutoSize        =   -1  'True
            Caption         =   "&Nome :"
            Height          =   210
            Left            =   300
            TabIndex        =   4
            Top             =   1400
            Width           =   495
         End
         Begin VB.Label LblEmpresaDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   3430
            TabIndex        =   49
            Top             =   1050
            Width           =   4950
         End
         Begin VB.Label LblEmpresa 
            AutoSize        =   -1  'True
            Caption         =   "&Empresa :"
            Height          =   210
            Left            =   2200
            TabIndex        =   47
            Top             =   1050
            Width           =   720
         End
         Begin VB.Label LblCodigo 
            AutoSize        =   -1  'True
            Caption         =   "&Código :"
            Height          =   210
            Left            =   300
            TabIndex        =   2
            Top             =   1050
            Width           =   585
         End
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
         Picture         =   "FrmContCusRateio.frx":49F3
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
         Picture         =   "FrmContCusRateio.frx":5145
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
         Picture         =   "FrmContCusRateio.frx":5897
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
         Picture         =   "FrmContCusRateio.frx":5FE9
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
         Picture         =   "FrmContCusRateio.frx":673B
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   315
         Left            =   5535
         TabIndex        =   40
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   315
         Left            =   7360
         TabIndex        =   41
         Top             =   5220
         Width           =   1500
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10830
         Top             =   5460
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
         Left            =   150
         Top             =   5460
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
               Picture         =   "FrmContCusRateio.frx":6CD5
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCusRateio.frx":6FF1
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCusRateio.frx":730D
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCusRateio.frx":7629
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCusRateio.frx":7F05
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCusRateio.frx":8221
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCusRateio.frx":8675
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCusRateio.frx":8AC9
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCusRateio.frx":8DE5
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   43
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmContCusRateio.frx":90FF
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
         TabIndex        =   44
         Top             =   4770
         Width           =   10500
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
Attribute VB_Name = "FrmContCusRateio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblContCusRateio As Recordset
Dim TblContCusRateioAux As Recordset
Dim Codigo As String
Dim FGrid As Boolean
Dim TabelaCriada As String
'******************* Item **********************************
Dim ColunaItemSel As String
Dim WithEvents TblGridContCusRateioItem As Recordset
Attribute TblGridContCusRateioItem.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '******************* Item **********************************
    TabelaTmp = "ContCusRateioItemTmp"
    IndiceTmp = "Codigo,CCusto"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
'******************* Item **********************************
    Set TblGridContCusRateioItem = New Recordset
'***********************************************************
    TabNavegacao.Tab = 0
'***********************************************************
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
    OptCodigo.Value = False
    OptNome.Value = False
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
    Ativa_Campos
    Limpa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtCodigo.Enabled = True
    TxtEmpresa.Enabled = True
    TxtNome.Enabled = True
    TxtCriterio.Enabled = True
    TxtGrupo.Enabled = True
    TxtObservacao.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtEmpresa.Enabled = False
    TxtNome.Enabled = False
    TxtCriterio.Enabled = False
    TxtGrupo.Enabled = False
    TxtObservacao.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblContCusRateio.EOF Or TblContCusRateio.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM ContCusRateio WHERE Codigo = " + MSqlStr(TblContCusRateio("Codigo"))
    Set TblContCusRateioAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblContCusRateioAux("Codigo"))) Then TxtCodigo = Trim(TblContCusRateioAux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblContCusRateioAux("Empresa"))) Then TxtEmpresa = Trim(TblContCusRateioAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblContCusRateioAux("Nome"))) Then TxtNome = Trim(TblContCusRateioAux("Nome")) Else TxtNome = ""
    If Not (IsNull(TblContCusRateioAux("Criterio"))) Then TxtCriterio = Trim(TblContCusRateioAux("Criterio")) Else TxtCriterio = ""
    If Not (IsNull(TblContCusRateioAux("Grupo"))) Then TxtGrupo = Trim(TblContCusRateioAux("Grupo")) Else TxtGrupo = ""
    If Not (IsNull(TblContCusRateioAux("Observacao"))) Then TxtObservacao = Trim(TblContCusRateioAux("Observacao")) Else TxtObservacao = ""
    DescricaoEmpresa
    DescricaoCriterio
    DescricaoGrupo
    Codigo = TxtCodigo
    DispLblNavegacao
'****************************************************************************************************************************
'****************************************************************************************************************************
'****************************************************************************************************************************
    On Error GoTo 0
'****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
'****************************************************************************************************************************
    DisplayItem
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtCodigo Then Exit Sub
    TabelaCriada = TxtCodigo
'******************* Item ***************************************************************************************************
    SQL = "DELETE ContCusRateioItemTmp"
    AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
    SQL = "INSERT INTO ContCusRateioItemTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContCusRateioItem " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Percentual > 0"
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub DispLblNavegacao()
    If TxtCodigo <> "" Then
        LblNavegacao = TxtCodigo + " " + TxtNome
        LblNavegacao.Visible = True
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtCodigo = "" Then Exit Sub
    For A = 0 To 2
        TxtGridItem(A) = ""
    Next A
    Botao_Gravar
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
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "#####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Nome": CpoTxt(NCpo) = TxtNome: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Criterio": CpoTxt(NCpo) = TxtCriterio: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Grupo": CpoTxt(NCpo) = TxtGrupo: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A255"
'******************* Item **********************************
    SQL = "DELETE ContCusRateioItem WHERE Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE ContCusRateio WHERE Codigo = " + MSqlStr(TxtCodigo)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        SQL = "INSERT INTO ContCusRateio(" + Chr(13)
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
        '******************* Item **********************************
            SQL = "INSERT INTO ContCusRateioItem "
            SQL = SQL + " SELECT * FROM ContCusRateioItemTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
            AbreTabela.SqlSELECT (SQL)
        '***********************************************************
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE ContCusRateio SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Codigo = " + MSqlStr(Codigo)
        AbreTabela.SqlSELECT (SQL)
        '******************* Item **********************************
        SQL = "INSERT INTO ContCusRateioItem "
        SQL = SQL + " SELECT * FROM ContCusRateioItemTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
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
    TabNavegacao.Tab = 0
    If TxtCodigo = "" Then Exit Sub
    FocoPoint = False
    TxtCodigo = ""
    TxtEmpresa = ""
    TxtNome = ""
    TxtCriterio = ""
    TxtGrupo = ""
    TxtObservacao = ""
    LblEmpresaDescricao.Caption = ""
    LblCriterioDescricao.Caption = ""
    LblGrupoDescricao.Caption = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
'***********************************************************
    If Opcao <> "C" Then TabNavegacao.Tab = 0
'******************* Item **********************************
    ScrollItem = 0
    For A = 0 To 2
        TxtGridItem(A) = ""
    Next A
    LblTotal.Caption = "0,0000"
'***********************************************************
    On Error Resume Next
    SQL = "DELETE ContCusRateioItemTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
'***********************************************************
    On Error Resume Next
    TblGridContCusRateioItem.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridContCusRateioItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridContCusRateioItem
'***********************************************************
End Sub
Private Sub Botao_Gravar()
'***********************************************************
    TabNavegacao.Tab = 0
'***********************************************************
    '****************************************************************************************************************************
    'If TxtCodigo  = "" Then TxtCodigo.SetFocus : Exit Sub
    'If TxtEmpresa  = "" Then TxtEmpresa.SetFocus : Exit Sub
    'If TxtNome  = "" Then TxtNome.SetFocus : Exit Sub
    'If TxtCriterio  = "" Then TxtCriterio.SetFocus : Exit Sub
    'If TxtGrupo  = "" Then TxtGrupo.SetFocus : Exit Sub
    'If TxtObservacao  = "" Then TxtObservacao.SetFocus : Exit Sub
    If MVal(LblTotal) <> 100 Then
       MsgBox "Rateio não fechado em 100 %", vbExclamation, "Atenção"
       TabNavegacao.Tab = 1
       CmdItem(0).SetFocus
       Exit Sub
    End If
    '****************************************************************************************************************************
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub PosicionarGrid()
'******************* Item **********************************
    PosL = 400
    ScrollItem.Min = 0
    ScrollItem.Value = 0
    ScrollItem.Max = 0
    For A = 0 To 2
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
    If TabNavegacao.Tab = 1 Then
        CmdItem_Click (0)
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
        TxtCodigo.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtCodigo.SetFocus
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
        TxtCodigo.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
        TxtCodigo.SetFocus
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
        OptCodigo.Visible = True
        OptNome.Visible = True
        Navega.Visible = True
        DoEvents
        OptCodigo.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "ContCusRateio.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de ContCusRateio"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridContCusRateio.Show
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
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbExclamation + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Codigo <> TxtCodigo Then
            SQL = "SELECT Codigo FROM CadContCusRateio WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblContCusRateio = AbreTabela.SqlSELECT(SQL)
            If Not (TblContCusRateio.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção"
                TxtCodigo.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
            If Msg = vbNo Then
                Proximo.SetFocus
                Exit Sub
            End If
        End If
        Gravar_Tabela
    End If
    'OptCodigo_Click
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
    TblContCusRateio.MoveFirst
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
    If TblContCusRateio.BOF Then Exit Sub
    TblContCusRateio.MovePrevious
    If TblContCusRateio.BOF Then Exit Sub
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
    If TblContCusRateio.EOF Then Exit Sub
    TblContCusRateio.MoveNext
    If TblContCusRateio.EOF Then Exit Sub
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
    TblContCusRateio.MoveLast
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
    Navega.SelStart = TblContCusRateio.AbsolutePosition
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
    TblContCusRateio.MoveFirst
    TblContCusRateio.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM ContCusRateio"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM ContCusRateio"
    SQL = SQL + " ORDER BY Codigo"
    Set TblContCusRateio = AbreTabela.SqlSELECT(SQL)
    TblContCusRateio.MoveFirst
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
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM ContCusRateio"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM ContCusRateio"
    SQL = SQL + " ORDER BY Nome"
    Set TblContCusRateio = AbreTabela.SqlSELECT(SQL)
    TblContCusRateio.MoveFirst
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
    If Opcao = "" Then Exit Sub
    If Opcao = "I" Then
        TxtCodigo = PSqlRegSeq("ContCusRateio")
        TxtCodigo.Locked = True
    Else
        TxtCodigo.Locked = False
        If FGrid = False Then
            SQL = "SELECT Max(ContCusRateio.Codigo) AS Codigo FROM ContCusRateio"
            Set TblContCusRateio = AbreTabela.SqlSELECT(SQL)
            TxtCodigo = MNull(TblContCusRateio("Codigo"))
        End If
        FGrid = False
    End If
    Set TblContCusRateio = Nothing
    MensStatusBar "[F1]-Grid"
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
    TxtCodigo.BackColor = &H80000016
End Sub

Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodigo = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCodigo
        FrmGridContCusRateio.Show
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
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtCodigo = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    Sendkeys "{TAB}"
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
    TxtCodigo = MFormat(TxtCodigo, "#####")
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    DispLblNavegacao
    SQL = "SELECT Codigo FROM ContCusRateio WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblContCusRateio = AbreTabela.SqlSELECT(SQL)
    If Not (TblContCusRateio.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção"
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
        MsgBox "Não Cadastrado", vbInformation, "Atenção"
        TxtCodigo.SetFocus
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
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção"
            TxtEmpresa = ""
            TxtEmpresa.SetFocus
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
    DispLblNavegacao
End Sub
Private Sub TxtCriterio_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCriterio.SelStart = 0
    TxtCriterio.SelLength = Len(TxtCriterio)
    TxtCriterio.BackColor = &H80000016
End Sub
Private Sub TxtCriterio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCriterio = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCriterio
        FrmGridContCusCriterio.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCriterio_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCriterio_LostFocus()
    TxtCriterio.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCriterio) <> 0 Then
        TxtCriterio = MFormat(TxtCriterio, "####")
        DescricaoCriterio
        TesteVinculo
    End If
End Sub
Private Sub DescricaoCriterio()
    If TxtCriterio = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM ContCusCriterio WHERE Codigo = " + MSqlStr(TxtCriterio)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCriterioDescricao.Caption = TblCons("Nome")
    Else
        LblCriterioDescricao.Caption = ""
        If TxtCriterio <> "" Then
            MsgBox "Criterio Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtCriterio = ""
            TxtCriterio.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtGrupo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtGrupo.SelStart = 0
    TxtGrupo.SelLength = Len(TxtGrupo)
    TxtGrupo.BackColor = &H80000016
End Sub
Private Sub TxtGrupo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtGrupo = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtGrupo
        FrmGridContCusGrupo.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGrupo_KeyPress(KeyAscii As Integer)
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
Private Sub TxtGrupo_LostFocus()
    TxtGrupo.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtGrupo) <> 0 Then
        TxtGrupo = MFormat(TxtGrupo, "####")
        DescricaoGrupo
        TesteVinculo
    End If
End Sub
Private Sub TesteVinculo()
    If TxtCriterio = "" Then Exit Sub
    If TxtGrupo = "" Then Exit Sub
    SQL = "SELECT CCusto FROM ContCusGrupoItem " + Chr(13)
    SQL = SQL + " WHERE CCusto > " + MSqlStr("00000") + Chr(13)
    SQL = SQL + " AND Codigo = " + MSqlStr(TxtGrupo) + Chr(13)
    SQL = SQL + " INTERSECT" + Chr(13)
    SQL = SQL + " SELECT CCusto FROM ContCusCriterioItem " + Chr(13)
    SQL = SQL + " WHERE CCusto > " + MSqlStr("00000") + Chr(13)
    SQL = SQL + " AND Codigo = " + MSqlStr(TxtCriterio) + Chr(13)
    If PSqlCount(SQL) = 0 Then
       MsgBox "C.Custo dos Grupos Não Vinculados ao Critério", vbExclamation, "Atenção ! ! !"
       TxtGrupo.SetFocus
       Exit Sub
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
 End Sub
Private Sub DescricaoGrupo()
    If TxtGrupo = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM ContCusGrupo WHERE Codigo = " + MSqlStr(TxtGrupo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblGrupoDescricao.Caption = TblCons("Nome")
    Else
        LblGrupoDescricao.Caption = ""
        If TxtGrupo <> "" Then
            MsgBox "Grupo Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtGrupo = ""
            TxtGrupo.SetFocus
        End If
    End If
    Set TblCons = Nothing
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
        TabNavegacao.Tab = 1
        CmdItem(0).SetFocus
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtObservacao_LostFocus()
    TxtObservacao.BackColor = &H80000005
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
    If TxtCodigo = "" Then Exit Sub
    If ColunaItemSel = "" Then ColunaItemSel = "Empresa"
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " ContCusRateioItemTmp.Empresa As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CadEmpresa.Fantasia As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " ContCusRateioItemTmp.CCusto As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " CadCCusto.Nome||' '||CadCCusto.Referencia As " + DBGridItem.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " ContCusRateioItemTmp.Percentual As " + DBGridItem.Columns(4).DataField + "   " + Chr(13)
        SQL = SQL + " FROM ContCusRateioItemTmp,CadEmpresa,CadCCusto" + Chr(13)
        SQL = SQL + " WHERE ContCusRateioItemTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
        SQL = SQL + " WHERE ContCusRateioItemTmp.CCusto = CadCCusto.Codigo " + Chr(13)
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
            SQL = SQL + " ORDER BY " + ColClass + ",ContCusRateioItemTmp.Empresa,ContCusRateioItemTmp.CCusto"
        Else
            SQL = SQL + " ORDER BY ContCusRateioItemTmp.Empresa,ContCusRateioItemTmp.CCusto"
        End If
        '---------------------------------------------------------
        On Error Resume Next
        TblGridContCusRateioItem.Close
        On Error GoTo 0
        TblGridContCusRateioItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridItem.DataSource = TblGridContCusRateioItem
        If Not (TblGridContCusRateioItem.EOF) Then TblGridContCusRateioItem.MoveFirst
        '---------------------------------------------------------
        CmdItemDisp
        '---------------------------------------------------------
        Exit Sub
    End If
    If TxtGridItem(0) = "" Then
        TxtGridItem(0).SetFocus
        Exit Sub
    End If
    If TxtGridItem(0) = "" Then TxtGridItem(0).SetFocus: Exit Sub
    If TxtGridItem(1) = "" Then TxtGridItem(1).SetFocus: Exit Sub
    If TxtGridItem(2) = "" Then TxtGridItem(2).SetFocus: Exit Sub
    '-----------------------------------------
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para as Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção"
        Exit Sub
    End If
    '---------------- GRAVAR -----------------
    SQL = "DELETE ContCusRateioItemTmp " + Chr(13)
    SQL = SQL + "WHERE CCusto = " + MSqlStr(TxtGridItem(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO ContCusRateioItemTmp (" + Chr(13)
        SQL = SQL + "Codigo" + ", " + Chr(13)
        SQL = SQL + "CCusto" + ", " + Chr(13)
        SQL = SQL + "Percentual" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridItem(0)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridItem(2)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '---------------------------------------------------------
    DisplayItem
    '---------------------------------------------------------
    For A = 0 To 2
        TxtGridItem(A) = ""
    Next A
    TxtGridItem(0).SetFocus
End Sub
Private Sub DisplayItem()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " ContCusRateioItemTmp.CCusto As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadCCusto.Nome||' '||CadCCusto.Referencia As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " ContCusRateioItemTmp.Percentual As " + DBGridItem.Columns(2).DataField + "   " + Chr(13)
    SQL = SQL + " FROM ContCusRateioItemTmp,CadCCusto" + Chr(13)
    SQL = SQL + " WHERE ContCusRateioItemTmp.CCusto = CadCCusto.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY ContCusRateioItemTmp.CCusto"
    '---------------------------------------------------------
    On Error Resume Next
    TblGridContCusRateioItem.Close
    On Error GoTo 0
    TblGridContCusRateioItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridContCusRateioItem
    If Not (TblGridContCusRateioItem.EOF) Then TblGridContCusRateioItem.MoveLast
'***********************************************************
    CmdItemScroll.Min = 1
    If TblGridContCusRateioItem.RecordCount > 2 Then
       CmdItemScroll.Max = TblGridContCusRateioItem.RecordCount
    Else
       CmdItemScroll.Max = 2
    End If
    CmdItemScroll.Value = CmdItemScroll.Max
'***********************************************************
    Totalizar

End Sub
Private Sub CmdItemFirst_Click()
    On Error Resume Next
    If Not (TblGridContCusRateioItem.EOF) Then TblGridContCusRateioItem.MoveFirst
    CmdItemFirst.SetFocus
'***********************************************************
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = 1
    CmdItemDisp
'***********************************************************
End Sub
Private Sub CmdItemPrevious_Click()
    On Error Resume Next
    If Not TblGridContCusRateioItem.BOF Then TblGridContCusRateioItem.MovePrevious
    If DBGridItem.Row < 0 Then TblGridContCusRateioItem.MoveFirst
    CmdItemPrevious.SetFocus
'***********************************************************
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value - 1
    CmdItemDisp
'***********************************************************
End Sub
Private Sub CmdItemNext_Click()
    On Error Resume Next
    If Not TblGridContCusRateioItem.EOF Then TblGridContCusRateioItem.MoveNext
    If DBGridItem.Row < 0 Then TblGridContCusRateioItem.MoveLast
    CmdItemNext.SetFocus
'***********************************************************
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value + 1
    CmdItemDisp
'***********************************************************
End Sub
Private Sub CmdItemLast_Click()
    On Error Resume Next
    If Not (TblGridContCusRateioItem.EOF) Then TblGridContCusRateioItem.MoveLast
    CmdItemLast.SetFocus
'***********************************************************
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = CmdItemScroll.Max
'***********************************************************
End Sub
Private Sub CmdItemScroll_Scroll()
    On Error Resume Next
    If Not (TblGridContCusRateioItem.EOF) Then TblGridContCusRateioItem.MoveFirst
    For A = 1 To CmdItemScroll.Value - 1
        If Not TblGridContCusRateioItem.EOF Then TblGridContCusRateioItem.MoveNext
    Next A
    If DBGridItem.Row < 0 Then TblGridContCusRateioItem.MoveLast
    CmdItemDisp
End Sub
Private Sub CmdItemDisp()
   On Error Resume Next
    ColunaItemSel = DBGridItem.Columns(DBGridItem.SelStartCol).DataField
    CmdItem(2).ToolTipText = "Classificar por " + ColunaItemSel
    On Error Resume Next
    For A = 0 To 2
        TxtGridItem(A) = DBGridItem.Columns(A)
    Next A
 End Sub
Private Sub DBGridItem_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaItemSel = DBGridItem.Columns(DBGridItem.SelStartCol).DataField
    CmdItem(2).ToolTipText = "Classificar por " + ColunaItemSel
    On Error Resume Next
    For A = 0 To 2
        TxtGridItem(A) = DBGridItem.Columns(A)
    Next A
    TxtGridItem(0).SetFocus
End Sub
Private Sub TxtGridItem_GotFocus(Index As Integer)
    '----------------------------------------------------------------------------------
    If Index = 0 Or Index = 2 Then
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
    If Index = 0 Or Index = 2 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridItem(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridItem(Index)
            If Index = 0 Then
               FrmGridCadEmpresa.Show
            Else
               FrmGridCadCCusto.Show
            End If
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
        If Index = 2 Then
            CmdItem(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridItem_LostFocus(Index As Integer)
    Dim Masc(2) As String
    Masc(0) = ""                        'CCusto
    Masc(1) = ""                        'Nome
    Masc(2) = "999#,###"                'Percentual
    TxtGridItem(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridItem(0) = "" And FocoPoint = False Then
        For A = 0 To 2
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
            TxtGridItem(Index) = Vinculo_CCusto(TxtGridItem(Index))
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " ContCusRateioItemTmp.CCusto As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadCCusto.Nome||' '||CadCCusto.Referencia As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " ContCusRateioItemTmp.Percentual As " + DBGridItem.Columns(2).DataField + "   " + Chr(13)
            SQL = SQL + " FROM ContCusRateioItemTmp,CadCCusto" + Chr(13)
            SQL = SQL + " WHERE ContCusRateioItemTmp.CCusto = CadCCusto.Codigo " + Chr(13)
            SQL = SQL + " AND   ContCusRateioItemTmp.CCusto = " + MSqlStr(TxtGridItem(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 2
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
            SQL = "SELECT Nome,Referencia FROM CadCCusto " + Chr(13)
            SQL = SQL + "WHERE " + Chr(13)
            SQL = SQL + "Codigo = " + MSqlStr(TxtGridItem(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                 MsgBox "Não Cadastrado", vbInformation, "Atenção"
                 TxtGridItem(Index).SetFocus
                 Set TblCons = Nothing
                 Exit Sub
            Else
                TxtGridItem(Index + 1) = TblCons("Nome") + " " + TblCons("Referencia")
                Set TblCons = Nothing
            End If
        End If
 
    End If
End Sub
Private Sub Totalizar()
      SQL = "SELECT SUM(Percentual) AS Total FROM ContCusRateioItemTmp " + Chr(13)
      Set TblCons = AbreTabela.SqlSELECT(SQL)
      LblTotal = MFormat(TblCons("Total"), "99999999.99#,####")
      Set TblCons = Nothing
End Sub
Private Sub CmdGerarRateio_Click()
    Me.Hide
    Msg = MsgBox("Deseja Gerar Percentais Automático Baseado nos Vínculos ???", vbExclamation + vbYesNo, "Atenção!")
    Me.Show
    DoEvents
    If Msg = vbYes Then
        '************************************************************************************************
        SQL = " DELETE ContCusRateioItemTmp"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************
        SQL = " SELECT SUM(Valor) AS Total  FROM ContCusCriterioItem " + Chr(13)
        SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCriterio) + Chr(13)
        SQL = SQL + " AND CCusto IN(SELECT CCusto FROM ContCusGrupoItem WHERE Codigo = " + MSqlStr(TxtGrupo) + ")"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Total = TblCons("Total")
        Set TblCons = Nothing
        '************************************************************************************************
        SQL = " SELECT *  FROM ContCusCriterioItem " + Chr(13)
        SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCriterio) + Chr(13)
        SQL = SQL + " AND CCusto IN(SELECT CCusto FROM ContCusGrupoItem WHERE Codigo = " + MSqlStr(TxtGrupo) + ")"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            PercTotal = 100
            '************************************************************************************************
            TblCons.MoveFirst
            '************************************************************************************************
            While Not (TblCons.EOF)
                If TblCons("Valor") > 0 Then
                    '************************************************************************************************
                    Perc = MFormat(TblCons("Valor") / Total * 100, "99#,###")
                    '************************************************************************************************
                    PercTotal = PercTotal - MVal(Perc)
                    '************************************************************************************************
                    SQL = "INSERT INTO ContCusRateioItemTmp (" + Chr(13)
                    SQL = SQL + "Codigo" + ", " + Chr(13)
                    SQL = SQL + "CCusto" + ", " + Chr(13)
                    SQL = SQL + "Percentual" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("CCusto")) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(Perc) + ") " + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************
                End If
                TblCons.MoveNext
            Wend
        End If
        '************************************************************************************************
        SQL = " UPDATE ContCusRateioItemTmp SET "
        SQL = SQL + " Percentual = Percentual + " + MSqlNum(Perc)
        SQL = SQL + " WHERE CCusto = " + MSqlStr(TblCons("CCusto"))
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '************************************************************************************************
    DisplayItem
    '************************************************************************************************
    For A = 0 To 2
        TxtGridItem(A) = ""
    Next A
    CmdItem(0).SetFocus
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
