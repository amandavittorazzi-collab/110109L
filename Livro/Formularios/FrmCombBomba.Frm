VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmCombBomba 
   Caption         =   "Cadastro de Bombas de Combustíveis"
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
   Icon            =   "FrmCombBomba.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FrmPrincipal 
      Height          =   5925
      Left            =   50
      TabIndex        =   0
      Top             =   450
      Width           =   11355
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4515
         Left            =   60
         TabIndex        =   1
         Top             =   200
         Width           =   11265
         _ExtentX        =   19870
         _ExtentY        =   7964
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         TabCaption(0)   =   "Cadastro"
         TabPicture(0)   =   "FrmCombBomba.frx":08CA
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "FraPrincipalCadastro"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Lacres"
         TabPicture(1)   =   "FrmCombBomba.frx":08E6
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FraPrincipalLacre"
         Tab(1).ControlCount=   1
         Begin VB.Frame FraPrincipalLacre 
            Height          =   4000
            Left            =   -74880
            TabIndex        =   27
            Top             =   350
            Width           =   11000
            Begin VB.Frame FraLacrePrincipal 
               Caption         =   "FraLacrePrincipal"
               Height          =   3105
               Left            =   250
               TabIndex        =   28
               Top             =   450
               Width           =   10500
               Begin VB.Frame FraLacre 
                  Caption         =   "FraLacre"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   29
                  Top             =   150
                  Width           =   10300
                  Begin VB.HScrollBar ScrollLacre 
                     Height          =   255
                     LargeChange     =   1100
                     Left            =   2700
                     Max             =   6010
                     SmallChange     =   600
                     TabIndex        =   34
                     Top             =   2340
                     Width           =   7400
                  End
                  Begin VB.Frame FraLacreBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   30
                     Top             =   2300
                     Width           =   1300
                     Begin Threed.SSCommand CmdLacre 
                        Height          =   300
                        Index           =   0
                        Left            =   0
                        TabIndex        =   31
                        ToolTipText     =   "Incluir/Alterar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmCombBomba.frx":0902
                     End
                     Begin Threed.SSCommand CmdLacre 
                        Height          =   300
                        Index           =   1
                        Left            =   300
                        TabIndex        =   32
                        ToolTipText     =   "Excluir"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmCombBomba.frx":0C1C
                     End
                     Begin Threed.SSCommand CmdLacre 
                        Height          =   300
                        Index           =   2
                        Left            =   600
                        TabIndex        =   33
                        ToolTipText     =   "Classificar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmCombBomba.frx":0D76
                     End
                  End
                  Begin VB.Frame FraLacreBase 
                     Caption         =   "FraLacreBase"
                     Height          =   2100
                     Left            =   680
                     TabIndex        =   35
                     Top             =   120
                     Width           =   9500
                     Begin VB.Frame FraLacreNavega 
                        Caption         =   "FraLacreNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   36
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridLacre 
                           Bindings        =   "FrmCombBomba.frx":1310
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   37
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
                              DataField       =   "Sequencia"
                              Caption         =   "Seq"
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
                           BeginProperty Column02 
                              DataField       =   "Lacre"
                              Caption         =   "Lacre"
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
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column02 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                           EndProperty
                        End
                     End
                     Begin VB.Frame FraLacreDados 
                        Caption         =   "                                                                                           FraLacreDados"
                        Height          =   500
                        Left            =   200
                        TabIndex        =   38
                        Top             =   1500
                        Width           =   13300
                        Begin VB.TextBox TxtGridLacre 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   2
                           Left            =   930
                           TabIndex        =   41
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacre 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           TabIndex        =   40
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLacre 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   360
                           TabIndex        =   39
                           Top             =   0
                           Width           =   280
                        End
                     End
                  End
                  Begin VB.CommandButton CmdLacreFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCombBomba.frx":1328
                     Style           =   1  'Graphical
                     TabIndex        =   42
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdLacrePrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCombBomba.frx":1BF2
                     Style           =   1  'Graphical
                     TabIndex        =   43
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdLacreNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCombBomba.frx":24BC
                     Style           =   1  'Graphical
                     TabIndex        =   44
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdLacreLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCombBomba.frx":2D86
                     Style           =   1  'Graphical
                     TabIndex        =   45
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin MSComctlLib.Slider CmdLacreScroll 
                     Height          =   1335
                     Left            =   450
                     TabIndex        =   46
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
         Begin VB.Frame FraPrincipalCadastro 
            Height          =   4000
            Left            =   120
            TabIndex        =   2
            Top             =   350
            Width           =   11000
            Begin VB.ListBox ListaBico 
               Appearance      =   0  'Flat
               BackColor       =   &H80000018&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1185
               Left            =   405
               Sorted          =   -1  'True
               TabIndex        =   51
               Top             =   2580
               Width           =   7575
            End
            Begin VB.TextBox TxtEmpresa 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   3100
               MaxLength       =   2
               TabIndex        =   48
               Top             =   420
               Width           =   420
            End
            Begin VB.TextBox TxtCodigo 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1350
               MaxLength       =   2
               TabIndex        =   4
               Top             =   420
               Width           =   420
            End
            Begin VB.TextBox TxtNome 
               Height          =   315
               Left            =   1350
               MaxLength       =   50
               TabIndex        =   6
               Top             =   765
               Width           =   6650
            End
            Begin VB.TextBox TxtSerie 
               Height          =   315
               Left            =   1350
               MaxLength       =   32
               TabIndex        =   8
               Top             =   1125
               Width           =   3600
            End
            Begin VB.TextBox TxtFabricante 
               Height          =   315
               Left            =   1350
               MaxLength       =   60
               TabIndex        =   12
               Top             =   1470
               Width           =   6650
            End
            Begin VB.TextBox TxtModelo 
               Height          =   315
               Left            =   1350
               MaxLength       =   60
               TabIndex        =   14
               Top             =   1815
               Width           =   6650
            End
            Begin VB.TextBox TxtTipo_Medicao 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   7650
               MaxLength       =   1
               TabIndex        =   10
               Top             =   1125
               Width           =   330
            End
            Begin VB.Label LblEmpresaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   3550
               TabIndex        =   49
               Top             =   420
               Width           =   4455
            End
            Begin VB.Label LblEmpresa 
               AutoSize        =   -1  'True
               Caption         =   "&Empresa :"
               Height          =   210
               Left            =   2300
               TabIndex        =   47
               Top             =   420
               Width           =   720
            End
            Begin VB.Label LblCodigo 
               AutoSize        =   -1  'True
               Caption         =   "&Código :"
               Height          =   210
               Left            =   405
               TabIndex        =   3
               Top             =   420
               Width           =   585
            End
            Begin VB.Image Image1 
               BorderStyle     =   1  'Fixed Single
               Enabled         =   0   'False
               Height          =   1575
               Left            =   9000
               Picture         =   "FrmCombBomba.frx":3650
               Stretch         =   -1  'True
               Top             =   300
               Width           =   1635
            End
            Begin VB.Label LblNome 
               AutoSize        =   -1  'True
               Caption         =   "&Nome :"
               Height          =   210
               Left            =   405
               TabIndex        =   5
               Top             =   765
               Width           =   495
            End
            Begin VB.Label LblLista 
               BackColor       =   &H00000080&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000005&
               Height          =   225
               Left            =   405
               TabIndex        =   50
               Top             =   2325
               Width           =   7575
            End
            Begin VB.Label LblSerie 
               AutoSize        =   -1  'True
               Caption         =   "&Série :"
               Height          =   210
               Left            =   405
               TabIndex        =   7
               Top             =   1125
               Width           =   465
            End
            Begin VB.Label LblFabricante 
               AutoSize        =   -1  'True
               Caption         =   "&Fabricante :"
               Height          =   210
               Left            =   405
               TabIndex        =   11
               Top             =   1470
               Width           =   855
            End
            Begin VB.Label LblModelo 
               AutoSize        =   -1  'True
               Caption         =   "&Modelo :"
               Height          =   210
               Left            =   405
               TabIndex        =   13
               Top             =   1830
               Width           =   600
            End
            Begin VB.Label LblTipo_Medicao 
               AutoSize        =   -1  'True
               Caption         =   "&Medição (0-Analógica 1-Digital) :"
               Height          =   210
               Left            =   5200
               TabIndex        =   9
               Top             =   1125
               Width           =   2340
            End
         End
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   16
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
         TabIndex        =   17
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCombBomba.frx":71B9
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   18
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCombBomba.frx":790B
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   19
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
         TabIndex        =   20
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCombBomba.frx":805D
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   21
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCombBomba.frx":87AF
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   22
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCombBomba.frx":8F01
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   315
         Left            =   5535
         TabIndex        =   23
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   7360
         TabIndex        =   24
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10890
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
         Left            =   0
         Top             =   5430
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
               Picture         =   "FrmCombBomba.frx":949B
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombBomba.frx":97B7
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombBomba.frx":9AD3
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombBomba.frx":9DEF
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombBomba.frx":A6CB
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombBomba.frx":A9E7
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombBomba.frx":AE3B
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombBomba.frx":B28F
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombBomba.frx":B5AB
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   15
         ToolTipText     =   "Efetivar"
         Top             =   5070
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmCombBomba.frx":B8C5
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
         Left            =   25
         TabIndex        =   26
         Top             =   4800
         Width           =   11265
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   25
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
Attribute VB_Name = "FrmCombBomba"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblCombBomba As Recordset
Dim TblCombBombaAux As Recordset
Dim Codigo As String
'********************************************************************************************************************************
Dim TabelaCriada As String
'********************************************************************************************************************************
'************************************************* LACRE ************************************************************************
'********************************************************************************************************************************
Dim ColunaLacreSel As String
Dim WithEvents TblGridCombBombaLacre As Recordset
Attribute TblGridCombBombaLacre.VB_VarHelpID = -1
'********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    '********************************************* LACRE ************************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "CombBombaLacreTmp"
    IndiceTmp = "Empresa,Codigo, Sequencia"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* LACRE ************************************************************************
    '****************************************************************************************************************************
    Set TblGridCombBombaLacre = New Recordset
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
    OptCodigo.Visible = False
    OptEmpresa.Visible = False
    OptCodigo.Value = False
    OptEmpresa.Value = False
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
    TxtEmpresa.Enabled = True
    TxtNome.Enabled = True
    TxtSerie.Enabled = True
    TxtTipo_Medicao.Enabled = True
    TxtFabricante.Enabled = True
    TxtModelo.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtEmpresa.Enabled = False
    TxtNome.Enabled = False
    TxtSerie.Enabled = False
    TxtTipo_Medicao.Enabled = False
    TxtFabricante.Enabled = False
    TxtModelo.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblCombBomba.EOF Or TblCombBomba.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM CombBomba WHERE Codigo = " + MSqlStr(TblCombBomba("Codigo"))
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCombBombaAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCombBombaAux("Codigo"))) Then TxtCodigo = Trim(TblCombBombaAux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblCombBombaAux("Empresa"))) Then TxtEmpresa = Trim(TblCombBombaAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblCombBombaAux("Nome"))) Then TxtNome = Trim(TblCombBombaAux("Nome")) Else TxtNome = ""
    If Not (IsNull(TblCombBombaAux("Serie"))) Then TxtSerie = Trim(TblCombBombaAux("Serie")) Else TxtSerie = ""
    If Not (IsNull(TblCombBombaAux("Tipo_Medicao"))) Then TxtTipo_Medicao = Trim(TblCombBombaAux("Tipo_Medicao")) Else TxtTipo_Medicao = ""
    If Not (IsNull(TblCombBombaAux("Fabricante"))) Then TxtFabricante = Trim(TblCombBombaAux("Fabricante")) Else TxtFabricante = ""
    If Not (IsNull(TblCombBombaAux("Modelo"))) Then TxtModelo = Trim(TblCombBombaAux("Modelo")) Else TxtModelo = ""
    DescricaoEmpresa
    Codigo = TxtCodigo
    DispLblNavegacao
    CarregaBico
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DisplayLacre
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtCodigo Then Exit Sub
    TabelaCriada = TxtCodigo
    '****************************************************************************************************************************
    '********************************************* LACRE ************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE CombBombaLacreTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO CombBombaLacreTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CombBombaLacre " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
    SQL = SQL + " AND   Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraLacreDados.Enabled = True
    Else
        FraLacreDados.Enabled = False
    End If
End Sub
Private Sub DispLblNavegacao()
    If TxtCodigo <> "" Then
        LblNavegacao = TxtCodigo + " " + TxtNome
        LblNavegacao.Visible = True
    End If
End Sub
Private Sub CarregaBico()
    LblLista.Caption = " BICO COMBUSTÍVEL               TANQUE"
    ListaBico.Clear
    SQL = " SELECT B.Codigo AS Codigo," + Chr(13)
    SQL = SQL + " T.Combustivel AS Combustivel," + Chr(13)
    SQL = SQL + " C.Nome AS NomeCombustivel," + Chr(13)
    SQL = SQL + " B.Tanque AS Tanque," + Chr(13)
    SQL = SQL + " T.Nome AS NomeTanque" + Chr(13)
    SQL = SQL + " FROM CombBico B,CombTanque T,CombCombustivel C" + Chr(13)
    SQL = SQL + " WHERE B.Tanque = T.Codigo" + Chr(13)
    SQL = SQL + " AND T.Combustivel = C.Codigo" + Chr(13)
    SQL = SQL + " AND B.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND B.Bomba = " + MSqlStr(TxtCodigo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = "  " + TblCons("Codigo") + "    " + TblCons("Combustivel") + "-" + Left(TblCons("NomeCombustivel") + Space(30), 30)
            Ms = Ms + TblCons("Tanque") + "-" + TblCons("NomeTanque")
            ListaBico.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '************************************************************************************************************************
    ListaBico.ListIndex = -1
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtCodigo = "" Then Exit Sub
    For A = 0 To 2
        TxtGridLacre(A) = ""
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Nome": CpoTxt(NCpo) = TxtNome: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Serie": CpoTxt(NCpo) = TxtSerie: CpoMas(NCpo) = "A32"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tipo_Medicao": CpoTxt(NCpo) = TxtTipo_Medicao: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Fabricante": CpoTxt(NCpo) = TxtFabricante: CpoMas(NCpo) = "A60"
    NCpo = NCpo + 1: Cpo(NCpo) = "Modelo": CpoTxt(NCpo) = TxtModelo: CpoMas(NCpo) = "A60"
    '****************************************************************************************************************************
    '********************************************* LACRE ************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE CombBombaLacre WHERE Empresa = " + MSqlStr(TxtEmpresa) + " AND Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE CombBomba WHERE Codigo = " + MSqlStr(TxtCodigo)
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO CombBomba(" + Chr(13)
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
        '****************************************************************************************************************************
        '********************************************* LACRE ************************************************************************
        '****************************************************************************************************************************
        SQL = "INSERT INTO CombBombaLacre "
        SQL = SQL + " SELECT * FROM CombBombaLacreTmp WHERE Empresa = " + MSqlStr(TxtEmpresa) + " AND Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CombBomba SET " + Chr(13)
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
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '********************************************* LACRE ************************************************************************
        '****************************************************************************************************************************
        SQL = "INSERT INTO CombBombaLacre "
        SQL = SQL + " SELECT * FROM CombBombaLacreTmp WHERE Empresa = " + MSqlStr(TxtEmpresa) + " AND Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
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
    If TxtCodigo = "" Then Exit Sub
    ListaBico.Clear
    FocoPoint = False
    TxtCodigo = ""
    TxtEmpresa = ""
    TxtNome = ""
    TxtSerie = ""
    TxtTipo_Medicao = ""
    TxtFabricante = ""
    TxtModelo = ""
    LblEmpresaDescricao.Caption = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
    '****************************************************************************************************************************
    '********************************************* LACRE ************************************************************************
    '****************************************************************************************************************************
    ScrollLacre = 0
    For A = 0 To 2
        TxtGridLacre(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE CombBombaLacreTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCombBombaLacre.Close
    On Error GoTo 0
    SQL = "SELECT 1 FROM DUAL"
    TblGridCombBombaLacre.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridLacre.DataSource = TblGridCombBombaLacre
    '****************************************************************************************************************************
End Sub
Private Sub Botao_Gravar()
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0

        '************************************************************************************************************************
        'If TxtCodigo  = "" Then TxtCodigo.SetFocus : Exit Sub
        'If TxtEmpresa  = "" Then TxtEmpresa.SetFocus : Exit Sub
        'If TxtNome  = "" Then TxtNome.SetFocus : Exit Sub
        'If TxtSerie  = "" Then TxtSerie.SetFocus : Exit Sub
        'If TxtTipo_Medicao  = "" Then TxtTipo_Medicao.SetFocus : Exit Sub
        'If TxtFabricante  = "" Then TxtFabricante.SetFocus : Exit Sub
        'If TxtModelo  = "" Then TxtModelo.SetFocus : Exit Sub
        '************************************************************************************************************************
        If Opcao <> "C" Then
            Gravar.Enabled = True
            Gravar.SetFocus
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
        OptEmpresa.Visible = True
        Navega.Visible = True
        DoEvents
        OptCodigo.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdListar" Then
        GeraRelatorio
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCombBomba.Show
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
Private Sub GeraRelatorio()
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = "CombBomba.Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("CombBomba.rpt") Then Sql_CombBomba
    '****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub Sql_CombBomba()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     CombBomba.Codigo," + Chr(13)
    SQL = SQL + "     CombBomba.Empresa," + Chr(13)
    SQL = SQL + "     CombBomba.Nome," + Chr(13)
    SQL = SQL + "     CombBomba.Serie," + Chr(13)
    SQL = SQL + "     CombBomba.FABRicante," + Chr(13)
    SQL = SQL + "     CombBomba.Modelo," + Chr(13)
    SQL = SQL + "     CombBomba.Tipo_Medicao," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     T" + UsuarioCodigo + "_WorkEmpRel.Data" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".CombBomba CombBomba," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel" + Chr(13)
    SQL = SQL + " WHERE CombBomba.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CombBomba.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CombBomba.Codigo ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Codigo <> TxtCodigo Then
            SQL = "SELECT Codigo FROM CadCombBomba WHERE Codigo = " + MSqlStr(TxtCodigo)
            SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
            Set TblCombBomba = AbreTabela.SqlSELECT(SQL)
            If Not (TblCombBomba.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção"
                TxtCodigo.SetFocus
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
    TblCombBomba.MoveFirst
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
    If TblCombBomba.BOF Then Exit Sub
    TblCombBomba.MovePrevious
    If TblCombBomba.BOF Then Exit Sub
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
    If TblCombBomba.EOF Then Exit Sub
    TblCombBomba.MoveNext
    If TblCombBomba.EOF Then Exit Sub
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
    TblCombBomba.MoveLast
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
    Navega.SelStart = TblCombBomba.AbsolutePosition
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
    TblCombBomba.MoveFirst
    TblCombBomba.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM CombBomba"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM CombBomba"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Codigo"
    Set TblCombBomba = AbreTabela.SqlSELECT(SQL)
    TblCombBomba.MoveFirst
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
Private Sub OptEmpresa_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM CombBomba"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM CombBomba"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblCombBomba = AbreTabela.SqlSELECT(SQL)
    TblCombBomba.MoveFirst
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
Private Sub PosicionarGrid()
    '****************************************************************************************************************************
    '********************************************* LACRE ************************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollLacre.Min = 0
    ScrollLacre.Value = 0
    ScrollLacre.Max = 0
    For A = 0 To 2
        TxtGridLacre(A).Alignment = DBGridLacre.Columns(A).Alignment
        TxtGridLacre(A).Top = 0
        TxtGridLacre(A).Left = PosL
        TxtGridLacre(A).Width = DBGridLacre.Columns(A).Width
        ScrollLacre.Max = ScrollLacre.Max + DBGridLacre.Columns(A).Width
        PosL = PosL + DBGridLacre.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraLacrePrincipal.Caption = ""
    FraLacre.Caption = ""
    FraLacreBase.Caption = ""
    FraLacreNavega.Caption = ""
    FraLacreDados.Caption = ""
    FraLacreBase.BorderStyle = 0
    FraLacreNavega.BorderStyle = 0
    FraLacreDados.BorderStyle = 0
    FraLacreBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridLacre.Left = 100
    DBGridLacre.Top = 50
    DBGridLacre.Height = 1500
    DBGridLacre.Width = PosL
    '****************************************************************************************************************************
    FraLacre.Left = 100
    FraLacre.Top = 150
    FraLacre.Height = 2800
    FraLacre.Width = 10300
    '****************************************************************************************************************************
    FraLacreBase.Left = 700
    FraLacreBase.Top = 120
    FraLacreBase.Height = 2100
    FraLacreBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraLacreNavega.Left = 0
    FraLacreNavega.Top = 0
    FraLacreNavega.Height = 1550
    FraLacreNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraLacreDados.Left = 0
    FraLacreDados.Top = 1600
    FraLacreDados.Height = 500
    FraLacreDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraLacreBotao.Left = 1000
    FraLacreBotao.Top = 2300
    FraLacreBotao.Height = 400
    FraLacreBotao.Width = 1300
    '****************************************************************************************************************************
    CmdLacreFirst.Left = 100
    CmdLacreFirst.Top = 500
    CmdLacreFirst.Height = 300
    CmdLacreFirst.Width = 300
    '****************************************************************************************************************************
    CmdLacrePrevious.Left = 100
    CmdLacrePrevious.Top = 800
    CmdLacrePrevious.Height = 300
    CmdLacrePrevious.Width = 300
    '****************************************************************************************************************************
    CmdLacreNext.Left = 100
    CmdLacreNext.Top = 1100
    CmdLacreNext.Height = 300
    CmdLacreNext.Width = 300
    '****************************************************************************************************************************
    CmdLacreLast.Left = 100
    CmdLacreLast.Top = 1400
    CmdLacreLast.Height = 300
    CmdLacreLast.Width = 300
    '****************************************************************************************************************************
    CmdLacreScroll.Left = 500
    '****************************************************************************************************************************
End Sub
Private Sub ScrollLacre_Change()
    '****************************************************************************************************************************
    '********************************************* LACRE ************************************************************************
    '****************************************************************************************************************************
    FraLacreNavega.Left = -ScrollLacre.Value
    FraLacreDados.Left = -ScrollLacre.Value
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
   '****************************************************************************************************************************
    If TlbOpcoes.Buttons(1).Enabled = True Then
       TabNavegacao.Tab = 0
       Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtCodigo = "" Then
       TabNavegacao.Tab = 0
       TxtCodigo.SetFocus
       Exit Sub
    End If
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraLacreDados.Enabled = True
    Else
        FraLacreDados.Enabled = False
    End If
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 1 Then
        If Opcao = "I" Or Opcao = "A" Then
            CmdLacre_Click (0)
        Else
            CmdLacre(0).SetFocus
        End If
    End If
End Sub

Private Sub TxtCodigo_GotFocus()
    If Opcao = "" Then Exit Sub
    If Opcao = "I" Then
        If TxtCodigo = "" Then
            TxtCodigo = MFormat(MVal(PSqlMaxReg("CombBomba", "Codigo")) + 1, "##")
        End If
        TxtCodigo.Locked = True
    Else
        TxtCodigo.Locked = False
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
        FGrid = True
        Set Foco = Me.TxtCodigo
        FrmGridCombBomba.Show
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
        Exit Sub
        '   End If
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
    If TxtCodigo = "" Then Exit Sub
    TxtCodigo = MFormat(TxtCodigo, "##")
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    DispLblNavegacao
    SQL = "SELECT Codigo FROM CombBomba WHERE Codigo = " + MSqlStr(TxtCodigo)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCombBomba = AbreTabela.SqlSELECT(SQL)
    If Not (TblCombBomba.EOF) Then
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
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtNome = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtNome
        FrmGridNome.Show
    End If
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
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
    DispLblNavegacao
End Sub
Private Sub TxtSerie_GotFocus()
    TxtSerie.SelStart = 0
    TxtSerie.SelLength = Len(TxtSerie)
    TxtSerie.BackColor = &H80000016
End Sub
Private Sub TxtSerie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtSerie = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtSerie
        FrmGridSerie.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSerie_KeyPress(KeyAscii As Integer)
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
End Sub
Private Sub TxtSerie_LostFocus()
    TxtSerie.BackColor = &H80000005
End Sub
Private Sub TxtTipo_Medicao_GotFocus()
    TxtTipo_Medicao.SelStart = 0
    TxtTipo_Medicao.SelLength = Len(TxtTipo_Medicao)
    TxtTipo_Medicao.BackColor = &H80000016
End Sub
Private Sub TxtTipo_Medicao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipo_Medicao = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtTipo_Medicao
        FrmGridTipo_Medicao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTipo_Medicao_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("1") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipo_Medicao_LostFocus()
    TxtTipo_Medicao.BackColor = &H80000005
End Sub
Private Sub TxtFabricante_GotFocus()
    TxtFabricante.SelStart = 0
    TxtFabricante.SelLength = Len(TxtFabricante)
    TxtFabricante.BackColor = &H80000016
End Sub
Private Sub TxtFabricante_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtFabricante = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtFabricante
        FrmGridFabricante.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFabricante_KeyPress(KeyAscii As Integer)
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
End Sub
Private Sub TxtFabricante_LostFocus()
    TxtFabricante.BackColor = &H80000005
End Sub
Private Sub TxtModelo_GotFocus()
    TxtModelo.SelStart = 0
    TxtModelo.SelLength = Len(TxtModelo)
    TxtModelo.BackColor = &H80000016
End Sub
Private Sub TxtModelo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtModelo = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtModelo
        FrmGridModelo.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtModelo_KeyPress(KeyAscii As Integer)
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
End Sub
Private Sub TxtModelo_LostFocus()
    TxtModelo.BackColor = &H80000005
End Sub
'********************************************************************************************************************************
'************************************************* LACRE ************************************************************************
'********************************************************************************************************************************
Private Sub CmdLacre_GotFocus(Index As Integer)
    ScrollLacre.Value = 0
    FraLacreNavega.Left = 0
End Sub
Private Sub CmdLacre_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdLacre_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdLacre(Index).SetFocus
End Sub
Private Sub CmdLacre_Click(Index As Integer)
    If TxtCodigo = "" Then Exit Sub
    If ColunaLacreSel = "" Then ColunaLacreSel = "Sequencia"
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " CombBombaLacreTmp.Sequencia As " + DBGridLacre.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CombBombaLacreTmp.Data As " + DBGridLacre.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " CombBombaLacreTmp.Lacre As " + DBGridLacre.Columns(2).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  CombBombaLacreTmp" + Chr(13)
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaLacreSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaLacreSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",CombBombaLacreTmp.Sequencia"
        Else
            SQL = SQL + " ORDER BY CombBombaLacreTmp.Sequencia"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridCombBombaLacre.Close
        On Error GoTo 0
        TblGridCombBombaLacre.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridLacre.DataSource = TblGridCombBombaLacre
        If Not (TblGridCombBombaLacre.EOF) Then TblGridCombBombaLacre.MoveFirst
        '************************************************************************************************************************
        CmdLacreDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridLacre(0) = "" Then
        TxtGridLacre(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para as Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção"
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtGridLacre(0) = "" Then TxtGridLacre(0).SetFocus: Exit Sub
    If TxtGridLacre(1) = "" Then TxtGridLacre(1).SetFocus: Exit Sub
    If TxtGridLacre(2) = "" Then TxtGridLacre(2).SetFocus: Exit Sub
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE CombBombaLacreTmp " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Sequencia = " + MSqlStr(TxtGridLacre(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO CombBombaLacreTmp (" + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "Codigo" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "Data" + ", " + Chr(13)
        SQL = SQL + "Lacre" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLacre(0)) + ", " + Chr(13)
        SQL = SQL + MSqlDat(TxtGridLacre(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLacre(2)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayLacre
    '****************************************************************************************************************************
    For A = 0 To 2
        TxtGridLacre(A) = ""
    Next A
    TxtGridLacre(0).SetFocus
End Sub
Private Sub DisplayLacre()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " CombBombaLacreTmp.Sequencia As " + DBGridLacre.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CombBombaLacreTmp.Data As " + DBGridLacre.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CombBombaLacreTmp.Lacre As " + DBGridLacre.Columns(2).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  CombBombaLacreTmp" + Chr(13)
    SQL = SQL + " ORDER BY CombBombaLacreTmp.Sequencia"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCombBombaLacre.Close
    On Error GoTo 0
    TblGridCombBombaLacre.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridLacre.DataSource = TblGridCombBombaLacre
    If Not (TblGridCombBombaLacre.EOF) Then TblGridCombBombaLacre.MoveLast
    '****************************************************************************************************************************
    CmdLacreScroll.Min = 1
    If TblGridCombBombaLacre.RecordCount > 2 Then
        CmdLacreScroll.Max = TblGridCombBombaLacre.RecordCount
    Else
        CmdLacreScroll.Max = 2
    End If
    CmdLacreScroll.Value = CmdLacreScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdLacreFirst_Click()
    On Error Resume Next
    If Not (TblGridCombBombaLacre.EOF) Then TblGridCombBombaLacre.MoveFirst
    CmdLacreFirst.SetFocus
    '****************************************************************************************************************************
    CmdLacreScroll.Min = 1
    CmdLacreScroll.Value = 1
    CmdLacreDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdLacrePrevious_Click()
    On Error Resume Next
    If Not TblGridCombBombaLacre.BOF Then TblGridCombBombaLacre.MovePrevious
    If DBGridLacre.Row < 0 Then TblGridCombBombaLacre.MoveFirst
    CmdLacrePrevious.SetFocus
    '****************************************************************************************************************************
    If CmdLacreScroll.Value > CmdLacreScroll.Min Then CmdLacreScroll.Value = CmdLacreScroll.Value - 1
    CmdLacreDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdLacreNext_Click()
    On Error Resume Next
    If Not TblGridCombBombaLacre.EOF Then TblGridCombBombaLacre.MoveNext
    If DBGridLacre.Row < 0 Then TblGridCombBombaLacre.MoveLast
    CmdLacreNext.SetFocus
    '****************************************************************************************************************************
    If CmdLacreScroll.Value < CmdLacreScroll.Max Then CmdLacreScroll.Value = CmdLacreScroll.Value + 1
    CmdLacreDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdLacreLast_Click()
    On Error Resume Next
    If Not (TblGridCombBombaLacre.EOF) Then TblGridCombBombaLacre.MoveLast
    CmdLacreLast.SetFocus
    '****************************************************************************************************************************
    CmdLacreScroll.Min = 1
    CmdLacreScroll.Value = CmdLacreScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdLacreScroll_Scroll()
    On Error Resume Next
    If Not (TblGridCombBombaLacre.EOF) Then TblGridCombBombaLacre.MoveFirst
    For A = 1 To CmdLacreScroll.Value - 1
        If Not TblGridCombBombaLacre.EOF Then TblGridCombBombaLacre.MoveNext
    Next A
    If DBGridLacre.Row < 0 Then TblGridCombBombaLacre.MoveLast
    CmdLacreDisp
End Sub
Private Sub CmdLacreDisp()
    On Error Resume Next
    ColunaLacreSel = DBGridLacre.Columns(DBGridLacre.SelStartCol).DataField
    CmdLacre(2).ToolTipText = "Classificar por " + ColunaLacreSel
    On Error Resume Next
    For A = 0 To 2
        TxtGridLacre(A) = DBGridLacre.Columns(A)
    Next A
End Sub
Private Sub DBGridLacre_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaLacreSel = DBGridLacre.Columns(DBGridLacre.SelStartCol).DataField
    CmdLacre(2).ToolTipText = "Classificar por " + ColunaLacreSel
    On Error Resume Next
    For A = 0 To 2
        TxtGridLacre(A) = DBGridLacre.Columns(A)
    Next A
    TxtGridLacre(0).SetFocus
End Sub
Private Sub TxtGridLacre_GotFocus(Index As Integer)
    If Index = 0 Then
        TxtGridLacre(0).ToolTipText = "Sequencial automático - Branquear para sair"
        If (TxtGridLacre(Index) = "" Or Val(TxtGridLacre(Index)) = 0) Then
            SQL = "SELECT Max(Sequencia) FROM CombBombaLacreTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons(0)) Then
                Sequencial = 1
            Else
                Sequencial = TblCons(0) + 1
            End If
            Set TblCons = Nothing
            TxtGridLacre(0) = MFormat(Sequencial, "###")
            '********************************************************************************************************************
            SQL = "SELECT Max(Sequencia) FROM CombBombaLacreTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblCons(0))) Then
                If Sequencia < TblCons(0) + 1 Then
                    Sequencia = TblCons(0) + 1
                    TxtGridLacre(0) = MFormat(Sequencial, "###")
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
    '****************************************************************************************************************************
    If Index = 1 Then
        If (TxtGridLacre(Index) = "" Or Val(TxtGridLacre(Index)) = 0) Then
            TxtGridLacre(Index) = CStr(TblWorkEmp("Data"))
        End If
    End If
    '****************************************************************************************************************************
    TxtGridLacre(Index).SelStart = 0
    TxtGridLacre(Index).SelLength = Len(TxtGridLacre(Index))
    TxtGridLacre(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridLacre(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollLacre.Value = ScrollPosicao
    FraLacreNavega.Left = -ScrollLacre.Value
End Sub
Private Sub TxtGridLacre_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridLacre_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridLacre(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 2 Then
            CmdLacre(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 1 Then
        If KeyAscii = Asc("/") Then Exit Sub
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridLacre_LostFocus(Index As Integer)
    Dim Masc(2) As String
    Masc(0) = "###"                     'Sequencia
    Masc(1) = "##/##/####"              'Data
    Masc(2) = ""                        'Lacre
    TxtGridLacre(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridLacre(0) = "" And FocoPoint = False Then
        For A = 0 To 2
            TxtGridLacre(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridLacre(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridLacre(Index): Mascara: TxtGridLacre(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " CombBombaLacreTmp.Sequencia As " + DBGridLacre.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CombBombaLacreTmp.Data As " + DBGridLacre.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CombBombaLacreTmp.Lacre As " + DBGridLacre.Columns(2).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  CombBombaLacreTmp" + Chr(13)
            SQL = SQL + " WHERE CombBombaLacreTmp.Sequencia = " + MSqlStr(TxtGridLacre(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 2
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridLacre(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridLacre(A): Mascara: TxtGridLacre(A) = MascRet
                        End If
                    Else
                        TxtGridLacre(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
