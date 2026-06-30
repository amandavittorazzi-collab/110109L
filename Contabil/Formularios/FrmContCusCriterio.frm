VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmContCusCriterio 
   Caption         =   "Cadastro de Critérios de Rateios"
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
   Icon            =   "FrmContCusCriterio.frx":0000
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
         TabPicture(0)   =   "FrmContCusCriterio.frx":08CA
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
         Tab(0).Control(6)=   "TxtCodigo"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "TxtEmpresa"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "TxtNome"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "TxtObservacao"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "Frame1"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "Frame2"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).ControlCount=   12
         TabCaption(1)   =   "Base de Valores e/ou Percentuais"
         TabPicture(1)   =   "FrmContCusCriterio.frx":08E6
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Label1"
         Tab(1).Control(1)=   "LblTotal"
         Tab(1).Control(2)=   "FraItemPrincipal"
         Tab(1).ControlCount=   3
         Begin VB.Frame Frame2 
            Caption         =   "Sistema:"
            ForeColor       =   &H000000FF&
            Height          =   900
            Left            =   3570
            TabIndex        =   11
            Top             =   3050
            Width           =   4845
            Begin VB.Frame Frame3 
               BorderStyle     =   0  'None
               Height          =   705
               Left            =   3450
               TabIndex        =   15
               Top             =   150
               Width           =   1335
               Begin VB.OptionButton OptSisBase 
                  Caption         =   "Valor"
                  Height          =   210
                  Index           =   1
                  Left            =   100
                  TabIndex        =   17
                  Top             =   360
                  Width           =   1065
               End
               Begin VB.OptionButton OptSisBase 
                  Caption         =   "Quantidade"
                  Height          =   210
                  Index           =   0
                  Left            =   100
                  TabIndex        =   16
                  Top             =   120
                  Width           =   11200
               End
            End
            Begin VB.OptionButton OptSistema 
               Caption         =   "Outros"
               Height          =   225
               Index           =   2
               Left            =   100
               TabIndex        =   14
               Top             =   630
               Width           =   1335
            End
            Begin VB.OptionButton OptSistema 
               Caption         =   "Folha de Pgto"
               Height          =   225
               Index           =   1
               Left            =   100
               TabIndex        =   13
               Top             =   420
               Width           =   1335
            End
            Begin VB.OptionButton OptSistema 
               Caption         =   "Faturamento"
               Height          =   225
               Index           =   0
               Left            =   100
               TabIndex        =   12
               Top             =   210
               Width           =   1335
            End
         End
         Begin VB.Frame Frame1 
            Caption         =   "Bases:"
            ForeColor       =   &H000000FF&
            Height          =   900
            Left            =   1500
            TabIndex        =   8
            Top             =   3050
            Width           =   1335
            Begin VB.OptionButton OptBase 
               Caption         =   "Percentual"
               Height          =   210
               Index           =   1
               Left            =   100
               TabIndex        =   10
               Top             =   540
               Width           =   1095
            End
            Begin VB.OptionButton OptBase 
               Caption         =   "Valor"
               Height          =   210
               Index           =   0
               Left            =   100
               TabIndex        =   9
               Top             =   300
               Width           =   885
            End
         End
         Begin VB.Frame FraItemPrincipal 
            Caption         =   "FraItemPrincipal"
            Height          =   3105
            Left            =   -74600
            TabIndex        =   18
            Top             =   400
            Width           =   10500
            Begin VB.Frame FraItem 
               Caption         =   "FraItem"
               Height          =   2800
               Left            =   100
               TabIndex        =   19
               Top             =   150
               Width           =   10300
               Begin VB.HScrollBar ScrollItem 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2700
                  Max             =   6010
                  SmallChange     =   600
                  TabIndex        =   24
                  Top             =   2340
                  Width           =   7400
               End
               Begin VB.Frame FraItemBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   20
                  Top             =   2300
                  Width           =   1300
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   21
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmContCusCriterio.frx":0902
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   22
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmContCusCriterio.frx":0C1C
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   23
                     ToolTipText     =   "Classificar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmContCusCriterio.frx":0D76
                  End
               End
               Begin VB.Frame FraItemBase 
                  Caption         =   "FraItemBase"
                  Height          =   2100
                  Left            =   680
                  TabIndex        =   25
                  Top             =   120
                  Width           =   9500
                  Begin VB.Frame FraItemNavega 
                     Caption         =   "FraItemNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   26
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridItem 
                        Bindings        =   "FrmContCusCriterio.frx":1310
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   27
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
                        BeginProperty Column01 
                           DataField       =   "Fantasia"
                           Caption         =   "Fantasia"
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
                        BeginProperty Column03 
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
                        BeginProperty Column04 
                           DataField       =   "Valor"
                           Caption         =   "Valor"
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
                              ColumnWidth     =   404,787
                           EndProperty
                           BeginProperty Column01 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1995,024
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column03 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   4064,882
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1604,976
                           EndProperty
                        EndProperty
                     End
                  End
                  Begin VB.Frame FraItemDados 
                     Caption         =   "                                                                                           FraItemDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   28
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   1230
                        Locked          =   -1  'True
                        TabIndex        =   32
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   4
                        Left            =   1515
                        TabIndex        =   33
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   930
                        TabIndex        =   31
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   645
                        Locked          =   -1  'True
                        TabIndex        =   30
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        TabIndex        =   29
                        Top             =   0
                        Width           =   280
                     End
                  End
               End
               Begin VB.CommandButton CmdItemFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmContCusCriterio.frx":1328
                  Style           =   1  'Graphical
                  TabIndex        =   34
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmContCusCriterio.frx":1BF2
                  Style           =   1  'Graphical
                  TabIndex        =   35
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmContCusCriterio.frx":24BC
                  Style           =   1  'Graphical
                  TabIndex        =   36
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmContCusCriterio.frx":2D86
                  Style           =   1  'Graphical
                  TabIndex        =   37
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin MSComctlLib.Slider CmdItemScroll 
                  Height          =   1335
                  Left            =   450
                  TabIndex        =   38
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
         Begin VB.TextBox TxtObservacao 
            Height          =   1245
            Left            =   1500
            MaxLength       =   255
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   7
            Top             =   1800
            Width           =   6900
         End
         Begin VB.TextBox TxtNome 
            Height          =   315
            Left            =   1500
            MaxLength       =   50
            TabIndex        =   5
            Top             =   1450
            Width           =   6900
         End
         Begin VB.TextBox TxtEmpresa 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2880
            MaxLength       =   2
            TabIndex        =   52
            Top             =   1100
            Width           =   420
         End
         Begin VB.TextBox TxtCodigo 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1500
            MaxLength       =   4
            TabIndex        =   3
            Top             =   1100
            Width           =   520
         End
         Begin VB.Label LblTotal 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,0000"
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
            TabIndex        =   55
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
            TabIndex        =   54
            Top             =   3660
            Width           =   645
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   2505
            Left            =   8490
            Picture         =   "FrmContCusCriterio.frx":3650
            Stretch         =   -1  'True
            Top             =   1100
            Width           =   2175
         End
         Begin VB.Label LblObservacao 
            AutoSize        =   -1  'True
            Caption         =   "&Observação :"
            Height          =   210
            Left            =   300
            TabIndex        =   6
            Top             =   1800
            Width           =   990
         End
         Begin VB.Label LblNome 
            AutoSize        =   -1  'True
            Caption         =   "&Nome :"
            Height          =   210
            Left            =   300
            TabIndex        =   4
            Top             =   1450
            Width           =   495
         End
         Begin VB.Label LblEmpresaDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   3330
            TabIndex        =   53
            Top             =   1100
            Width           =   5050
         End
         Begin VB.Label LblEmpresa 
            AutoSize        =   -1  'True
            Caption         =   "&Empresa :"
            Height          =   210
            Left            =   2100
            TabIndex        =   51
            Top             =   1100
            Width           =   720
         End
         Begin VB.Label LblCodigo 
            AutoSize        =   -1  'True
            Caption         =   "&Código :"
            Height          =   210
            Left            =   300
            TabIndex        =   2
            Top             =   1100
            Width           =   585
         End
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   39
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
         TabIndex        =   40
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContCusCriterio.frx":4796
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   41
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContCusCriterio.frx":4EE8
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   42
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
         TabIndex        =   43
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContCusCriterio.frx":563A
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   44
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContCusCriterio.frx":5D8C
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   45
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmContCusCriterio.frx":64DE
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   315
         Left            =   5535
         TabIndex        =   46
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   315
         Left            =   7360
         TabIndex        =   47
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
               Picture         =   "FrmContCusCriterio.frx":6A78
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCusCriterio.frx":6D94
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCusCriterio.frx":70B0
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCusCriterio.frx":73CC
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCusCriterio.frx":7CA8
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCusCriterio.frx":7FC4
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCusCriterio.frx":8418
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCusCriterio.frx":886C
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCusCriterio.frx":8B88
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   49
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmContCusCriterio.frx":8EA2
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
         TabIndex        =   50
         Top             =   4770
         Width           =   10500
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   48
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
Attribute VB_Name = "FrmContCusCriterio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblContCusCriterio As Recordset
Dim TblContCusCriterioAux As Recordset
Dim Codigo As String
Dim FGrid As Boolean
Dim TabelaCriada As String
Dim Sistemas(9) As String
'******************* Item **********************************
Dim ColunaItemSel As String
Dim WithEvents TblGridContCusCriterioItem As Recordset
Attribute TblGridContCusCriterioItem.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '******************* Item **********************************
    TabelaTmp = "ContCusCriterioItemTmp"
    IndiceTmp = "Codigo,Empresa"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
'******************* Item **********************************
    Set TblGridContCusCriterioItem = New Recordset
'***********************************************************
    TabNavegacao.Tab = 0
'***********************************************************
    PosicionarGrid
    Me.Show
    Ativa_Botao
'***********************************************************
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
    TxtObservacao.Enabled = True
    
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtEmpresa.Enabled = False
    TxtNome.Enabled = False
    TxtObservacao.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblContCusCriterio.EOF Or TblContCusCriterio.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM ContCusCriterio WHERE Codigo = " + MSqlStr(TblContCusCriterio("Codigo"))
    Set TblContCusCriterioAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblContCusCriterioAux("Codigo"))) Then TxtCodigo = Trim(TblContCusCriterioAux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblContCusCriterioAux("Empresa"))) Then TxtEmpresa = Trim(TblContCusCriterioAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblContCusCriterioAux("Nome"))) Then TxtNome = Trim(TblContCusCriterioAux("Nome")) Else TxtNome = ""
    If Not (IsNull(TblContCusCriterioAux("Observacao"))) Then TxtObservacao = Trim(TblContCusCriterioAux("Observacao")) Else TxtObservacao = ""
    If Not (IsNull(TblContCusCriterioAux("VrPer"))) Then OptBase(TblContCusCriterioAux("VrPer")).Value = True Else OptBase(0).Value = True
    If Not (IsNull(TblContCusCriterioAux("Sistema"))) Then OptSistema(TblContCusCriterioAux("Sistema")).Value = True Else OptSistema(2).Value = True
    If Not (IsNull(TblContCusCriterioAux("SistemaVrQtd"))) Then OptSisBase(TblContCusCriterioAux("SistemaVrQtd")).Value = True Else OptSisBase(1).Value = True
    DescricaoEmpresa
    Codigo = TxtCodigo
    DispLblNavegacao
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
    If TabelaCriada = TxtCodigo Then Exit Sub
    TabelaCriada = TxtCodigo
'******************* Item **********************************
    SQL = "DELETE ContCusCriterioItemTmp"
    AbreTabela.SqlSELECT (SQL)
'***********************************************************
    SQL = "INSERT INTO ContCusCriterioItemTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContCusCriterioItem " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo)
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
    For A = 0 To 4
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Nome": CpoTxt(NCpo) = TxtNome: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A255"
    If OptBase(0).Value = True Then NCpo = NCpo + 1: Cpo(NCpo) = "VrPer": CpoTxt(NCpo) = "0": CpoMas(NCpo) = "#"
    If OptBase(1).Value = True Then NCpo = NCpo + 1: Cpo(NCpo) = "VrPer": CpoTxt(NCpo) = "1": CpoMas(NCpo) = "#"
    If OptSistema(0).Value = True Then NCpo = NCpo + 1: Cpo(NCpo) = "Sistema": CpoTxt(NCpo) = "0": CpoMas(NCpo) = "#"
    If OptSistema(1).Value = True Then NCpo = NCpo + 1: Cpo(NCpo) = "Sistema": CpoTxt(NCpo) = "1": CpoMas(NCpo) = "#"
    If OptSistema(2).Value = True Then NCpo = NCpo + 1: Cpo(NCpo) = "Sistema": CpoTxt(NCpo) = "2": CpoMas(NCpo) = "#"
    If OptSisBase(0).Value = True Then NCpo = NCpo + 1: Cpo(NCpo) = "SistemaVrQtd": CpoTxt(NCpo) = "0": CpoMas(NCpo) = "#"
    If OptSisBase(1).Value = True Then NCpo = NCpo + 1: Cpo(NCpo) = "SistemaVrQtd": CpoTxt(NCpo) = "1": CpoMas(NCpo) = "#"
'******************* Item **********************************
    SQL = "DELETE ContCusCriterioItem WHERE Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE ContCusCriterio WHERE Codigo = " + MSqlStr(TxtCodigo)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        SQL = "INSERT INTO ContCusCriterio(" + Chr(13)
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
        '***********************************************************
        '******************* Item **********************************
            SQL = "INSERT INTO ContCusCriterioItem "
            SQL = SQL + " SELECT * FROM ContCusCriterioItemTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
            AbreTabela.SqlSELECT (SQL)
        '***********************************************************
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE ContCusCriterio SET " + Chr(13)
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
        SQL = "INSERT INTO ContCusCriterioItem "
        SQL = SQL + " SELECT * FROM ContCusCriterioItemTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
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
    If TxtCodigo = "" Then Exit Sub
    FocoPoint = False
    TxtCodigo = ""
    TxtEmpresa = ""
    TxtNome = ""
    TxtObservacao = ""
    LblEmpresaDescricao.Caption = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
'***********************************************************
    OptBase(0).Value = False
    OptBase(1).Value = False
    OptSistema(0).Value = False
    OptSistema(1).Value = False
    OptSistema(2).Value = False
    OptSisBase(0).Value = False
    OptSisBase(1).Value = False
'***********************************************************
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
'***********************************************************
    If Opcao <> "C" Then TabNavegacao.Tab = 0
'******************* Item **********************************
    ScrollItem = 0
    For A = 0 To 4
        TxtGridItem(A) = ""
    Next A
    LblTotal.Caption = "0,0000"
'***********************************************************
    On Error Resume Next
    SQL = "DELETE ContCusCriterioItemTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
'***********************************************************
    On Error Resume Next
    TblGridContCusCriterioItem.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridContCusCriterioItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridContCusCriterioItem
'***********************************************************
End Sub
Private Sub Botao_Gravar()
    If OptBase(1).Value = True And MVal(LblTotal) <> 100 Then
       Me.Hide
       MsgBox "Não Fechou em 100%", vbCritical, "Atenção"
       Me.Show: DoEvents
       TabNavegacao.Tab = 1
       CmdItem(0).SetFocus
       Exit Sub
    End If
'***********************************************************
    TabNavegacao.Tab = 0
'***********************************************************
    '****************************************************************************************************************************
    'If TxtCodigo  = "" Then TxtCodigo.SetFocus : Exit Sub
    'If TxtEmpresa  = "" Then TxtEmpresa.SetFocus : Exit Sub
    'If TxtNome  = "" Then TxtNome.SetFocus : Exit Sub
    'If TxtObservacao  = "" Then TxtObservacao.SetFocus : Exit Sub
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
        Imprimir.ReportFileName = CaminhoRelatorio + "ContCusCriterio.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de ContCusCriterio"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridContCusCriterio.Show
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
            SQL = "SELECT Codigo FROM CadContCusCriterio WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblContCusCriterio = AbreTabela.SqlSELECT(SQL)
            If Not (TblContCusCriterio.EOF) Then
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
    TblContCusCriterio.MoveFirst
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
    If TblContCusCriterio.BOF Then Exit Sub
    TblContCusCriterio.MovePrevious
    If TblContCusCriterio.BOF Then Exit Sub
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
    If TblContCusCriterio.EOF Then Exit Sub
    TblContCusCriterio.MoveNext
    If TblContCusCriterio.EOF Then Exit Sub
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
    TblContCusCriterio.MoveLast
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
    Navega.SelStart = TblContCusCriterio.AbsolutePosition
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
    TblContCusCriterio.MoveFirst
    TblContCusCriterio.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM ContCusCriterio"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM ContCusCriterio"
    SQL = SQL + " ORDER BY Codigo"
    Set TblContCusCriterio = AbreTabela.SqlSELECT(SQL)
    TblContCusCriterio.MoveFirst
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
    SQL = "SELECT Count(*) FROM ContCusCriterio"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM ContCusCriterio"
    SQL = SQL + " ORDER BY Nome"
    Set TblContCusCriterio = AbreTabela.SqlSELECT(SQL)
    TblContCusCriterio.MoveFirst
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
        TxtCodigo = PSqlRegSeq("ContCusCriterio")
        TxtCodigo.Locked = True
    Else
        TxtCodigo.Locked = False
        If FGrid = False Then
            SQL = "SELECT Max(ContCusCriterio.Codigo) AS Codigo FROM ContCusCriterio"
            Set TblContCusCriterio = AbreTabela.SqlSELECT(SQL)
            TxtCodigo = MNull(TblContCusCriterio("Codigo"))
        End If
        FGrid = False
    End If
    Set TblContCusCriterio = Nothing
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
        FrmGridContCusCriterio.Show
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
    TxtCodigo = MFormat(TxtCodigo, "####")
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    DispLblNavegacao
    SQL = "SELECT Codigo FROM ContCusCriterio WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblContCusCriterio = AbreTabela.SqlSELECT(SQL)
    If Not (TblContCusCriterio.EOF) Then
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
        SQL = SQL + " ContCusCriterioItemTmp.Empresa As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CadEmpresa.Fantasia As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " ContCusCriterioItemTmp.CCusto As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " CadCCusto.Nome||' '||CadCCusto.Referencia As " + DBGridItem.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " ContCusCriterioItemTmp.Valor As " + DBGridItem.Columns(4).DataField + "   " + Chr(13)
        SQL = SQL + " FROM ContCusCriterioItemTmp,CadEmpresa,CadCCusto" + Chr(13)
        SQL = SQL + " WHERE ContCusCriterioItemTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
        SQL = SQL + " AND   ContCusCriterioItemTmp.CCusto = CadCCusto.Codigo " + Chr(13)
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
            SQL = SQL + " ORDER BY " + ColClass + ",ContCusCriterioItemTmp.Empresa,ContCusCriterioItemTmp.CCusto"
        Else
            SQL = SQL + " ORDER BY ContCusCriterioItemTmp.Empresa,ContCusCriterioItemTmp.CCusto"
        End If
        '---------------------------------------------------------
        On Error Resume Next
        TblGridContCusCriterioItem.Close
        On Error GoTo 0
        TblGridContCusCriterioItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridItem.DataSource = TblGridContCusCriterioItem
        If Not (TblGridContCusCriterioItem.EOF) Then TblGridContCusCriterioItem.MoveFirst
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
    If TxtGridItem(3) = "" Then TxtGridItem(3).SetFocus: Exit Sub
    If TxtGridItem(4) = "" Then TxtGridItem(4).SetFocus: Exit Sub
    '-----------------------------------------
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para as Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção"
        Exit Sub
    End If
    '---------------- GRAVAR -----------------
    SQL = "DELETE ContCusCriterioItemTmp " + Chr(13)
    SQL = SQL + "WHERE Empresa = " + MSqlStr(TxtGridItem(0))
    SQL = SQL + "AND   CCusto  = " + MSqlStr(TxtGridItem(2))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO ContCusCriterioItemTmp (" + Chr(13)
        SQL = SQL + "Codigo" + ", " + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "CCusto" + ", " + Chr(13)
        SQL = SQL + "Valor" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridItem(0)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridItem(2)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridItem(4)) + ") " + Chr(13)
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
    SQL = SQL + " ContCusCriterioItemTmp.Empresa As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadEmpresa.Fantasia As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " ContCusCriterioItemTmp.CCusto As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CadCCusto.Nome||' '||CadCCusto.Referencia As " + DBGridItem.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " ContCusCriterioItemTmp.Valor As " + DBGridItem.Columns(4).DataField + "   " + Chr(13)
    SQL = SQL + " FROM ContCusCriterioItemTmp,CadEmpresa,CadCCusto" + Chr(13)
    SQL = SQL + " WHERE ContCusCriterioItemTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
    SQL = SQL + " AND   ContCusCriterioItemTmp.CCusto = CadCCusto.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY ContCusCriterioItemTmp.Empresa,ContCusCriterioItemTmp.CCusto"
    '---------------------------------------------------------
    On Error Resume Next
    TblGridContCusCriterioItem.Close
    On Error GoTo 0
    TblGridContCusCriterioItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridContCusCriterioItem
    If Not (TblGridContCusCriterioItem.EOF) Then TblGridContCusCriterioItem.MoveLast
'***********************************************************
    CmdItemScroll.Min = 1
    If TblGridContCusCriterioItem.RecordCount > 2 Then
       CmdItemScroll.Max = TblGridContCusCriterioItem.RecordCount
    Else
       CmdItemScroll.Max = 2
    End If
    CmdItemScroll.Value = CmdItemScroll.Max
'***********************************************************
    Totalizar
End Sub
Private Sub CmdItemFirst_Click()
    On Error Resume Next
    If Not (TblGridContCusCriterioItem.EOF) Then TblGridContCusCriterioItem.MoveFirst
    CmdItemFirst.SetFocus
'***********************************************************
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = 1
    CmdItemDisp
'***********************************************************
End Sub
Private Sub CmdItemPrevious_Click()
    On Error Resume Next
    If Not TblGridContCusCriterioItem.BOF Then TblGridContCusCriterioItem.MovePrevious
    If DBGridItem.Row < 0 Then TblGridContCusCriterioItem.MoveFirst
    CmdItemPrevious.SetFocus
'***********************************************************
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value - 1
    CmdItemDisp
'***********************************************************
End Sub
Private Sub CmdItemNext_Click()
    On Error Resume Next
    If Not TblGridContCusCriterioItem.EOF Then TblGridContCusCriterioItem.MoveNext
    If DBGridItem.Row < 0 Then TblGridContCusCriterioItem.MoveLast
    CmdItemNext.SetFocus
'***********************************************************
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value + 1
    CmdItemDisp
'***********************************************************
End Sub
Private Sub CmdItemLast_Click()
    On Error Resume Next
    If Not (TblGridContCusCriterioItem.EOF) Then TblGridContCusCriterioItem.MoveLast
    CmdItemLast.SetFocus
'***********************************************************
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = CmdItemScroll.Max
'***********************************************************
End Sub
Private Sub CmdItemScroll_Scroll()
    On Error Resume Next
    If Not (TblGridContCusCriterioItem.EOF) Then TblGridContCusCriterioItem.MoveFirst
    For A = 1 To CmdItemScroll.Value - 1
        If Not TblGridContCusCriterioItem.EOF Then TblGridContCusCriterioItem.MoveNext
    Next A
    If DBGridItem.Row < 0 Then TblGridContCusCriterioItem.MoveLast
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
        If Index = 2 Then TxtGridItem(4).SetFocus: Exit Sub
        If Index = 4 Then
            CmdItem(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridItem_LostFocus(Index As Integer)
    Dim Masc(4) As String
    Masc(0) = "##"                      'Empresa
    Masc(1) = ""                        'Fantasia
    Masc(2) = ""                        'CCusto
    Masc(3) = ""                        'Nome
    Masc(4) = "9999999999#,####"        'Valor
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
        If Index = 2 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " ContCusCriterioItemTmp.Empresa As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadEmpresa.Fantasia As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " ContCusCriterioItemTmp.CCusto As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " CadCCusto.Nome||' '||CadCCusto.Referencia As " + DBGridItem.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " ContCusCriterioItemTmp.Valor As " + DBGridItem.Columns(4).DataField + "   " + Chr(13)
            SQL = SQL + " FROM ContCusCriterioItemTmp,CadEmpresa,CadCCusto" + Chr(13)
            SQL = SQL + " WHERE ContCusCriterioItemTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
            SQL = SQL + " AND   ContCusCriterioItemTmp.CCusto = CadCCusto.Codigo " + Chr(13)
            SQL = SQL + " AND   ContCusCriterioItemTmp.Empresa = " + MSqlStr(TxtGridItem(0))
            SQL = SQL + " AND   ContCusCriterioItemTmp.CCusto = " + MSqlStr(TxtGridItem(Index))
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
            End If
            Set TblCons = Nothing
        End If
        If Index = 0 Then
            SQL = "SELECT Fantasia FROM CadEmpresa " + Chr(13)
            SQL = SQL + "WHERE " + Chr(13)
            SQL = SQL + "Codigo = " + MSqlStr(TxtGridItem(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                 MsgBox "Não Cadastrado", vbInformation, "Atenção"
                 TxtGridItem(Index).SetFocus
                 Set TblCons = Nothing
                 Exit Sub
            Else
                TxtGridItem(Index + 1) = TblCons("Fantasia")
                Set TblCons = Nothing
            End If
        End If

        If Index = 2 Then
            TxtGridItem(Index) = Vinculo_CCusto(TxtGridItem(Index))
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
      SQL = "SELECT SUM(Valor) AS Total FROM ContCusCriterioItemTmp " + Chr(13)
      Set TblCons = AbreTabela.SqlSELECT(SQL)
      LblTotal = MFormat(TblCons("Total"), "99999999.99#,####")
      
      Set TblCons = Nothing
      If OptBase(1).Value = True And MVal(LblTotal) > 100 Then
         Me.Hide
         MsgBox "Superior a 100%", vbExclamation, "Atenção"
         Me.Show: DoEvents
      End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
