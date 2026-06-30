VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmCadProdutoEmpresa 
   Caption         =   "Cadastro de Produtos  (Dados por Empresas)                 "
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
   Icon            =   "FrmCadProdutoEmpresa.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame 
      Height          =   5895
      Left            =   60
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.CommandButton CmdOkEfetivar 
         Enabled         =   0   'False
         Height          =   555
         Left            =   10590
         Picture         =   "FrmCadProdutoEmpresa.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   276
         ToolTipText     =   "EFETIVAR"
         Top             =   4560
         Width           =   540
      End
      Begin Threed.SSCommand CmdDemo 
         Height          =   555
         Left            =   10020
         TabIndex        =   275
         ToolTipText     =   "Demonstrativo de Custos"
         Top             =   4560
         Width           =   540
         _Version        =   65536
         _ExtentX        =   952
         _ExtentY        =   988
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmCadProdutoEmpresa.frx":1194
      End
      Begin VB.ListBox ListaGrupo 
         BackColor       =   &H00FFDFFB&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   384
         Left            =   2300
         TabIndex        =   274
         ToolTipText     =   "Duplo Click - GRAVAR e   Selecionar Produto"
         Top             =   4720
         Width           =   7650
      End
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4320
         Left            =   180
         TabIndex        =   1
         Top             =   120
         Width           =   10935
         _ExtentX        =   19288
         _ExtentY        =   7620
         _Version        =   393216
         Style           =   1
         Tabs            =   11
         Tab             =   4
         TabsPerRow      =   11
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
         TabCaption(0)   =   "Cadastro"
         TabPicture(0)   =   "FrmCadProdutoEmpresa.frx":15E6
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "FraTabCadastro"
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Validade"
         TabPicture(1)   =   "FrmCadProdutoEmpresa.frx":1602
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FraTabValidade"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Mix"
         TabPicture(2)   =   "FrmCadProdutoEmpresa.frx":161E
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "FraTabMix"
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "Promoção"
         TabPicture(3)   =   "FrmCadProdutoEmpresa.frx":163A
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "FraTabPromocao"
         Tab(3).ControlCount=   1
         TabCaption(4)   =   "Custo "
         TabPicture(4)   =   "FrmCadProdutoEmpresa.frx":1656
         Tab(4).ControlEnabled=   -1  'True
         Tab(4).Control(0)=   "FraTabCusto"
         Tab(4).Control(0).Enabled=   0   'False
         Tab(4).ControlCount=   1
         TabCaption(5)   =   "Praticado"
         TabPicture(5)   =   "FrmCadProdutoEmpresa.frx":1672
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "FraTabPraticado"
         Tab(5).ControlCount=   1
         TabCaption(6)   =   "Armazenagem"
         TabPicture(6)   =   "FrmCadProdutoEmpresa.frx":168E
         Tab(6).ControlEnabled=   0   'False
         Tab(6).Control(0)=   "FraTabArmazenagem"
         Tab(6).ControlCount=   1
         TabCaption(7)   =   "Demanda"
         TabPicture(7)   =   "FrmCadProdutoEmpresa.frx":16AA
         Tab(7).ControlEnabled=   0   'False
         Tab(7).Control(0)=   "FraTabDemanda"
         Tab(7).ControlCount=   1
         TabCaption(8)   =   "Campanha"
         TabPicture(8)   =   "FrmCadProdutoEmpresa.frx":16C6
         Tab(8).ControlEnabled=   0   'False
         Tab(8).Control(0)=   "FraTabCampanha"
         Tab(8).ControlCount=   1
         TabCaption(9)   =   "Histórico Custo/Venda/Pratic"
         TabPicture(9)   =   "FrmCadProdutoEmpresa.frx":16E2
         Tab(9).ControlEnabled=   0   'False
         Tab(9).Control(0)=   "FraTabHistorico"
         Tab(9).ControlCount=   1
         TabCaption(10)  =   "Vínculos"
         TabPicture(10)  =   "FrmCadProdutoEmpresa.frx":16FE
         Tab(10).ControlEnabled=   0   'False
         Tab(10).Control(0)=   "FraVinculo"
         Tab(10).ControlCount=   1
         Begin VB.Frame FraVinculo 
            Height          =   3915
            Left            =   -74970
            TabIndex        =   277
            Top             =   330
            Width           =   10875
            Begin VB.ListBox ListaProdutoVinculadoDisp 
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   480
               Left            =   30
               Sorted          =   -1  'True
               TabIndex        =   279
               Top             =   2910
               Width           =   10800
            End
            Begin VB.ListBox ListaProdutoVinculado 
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1530
               Left            =   30
               Sorted          =   -1  'True
               TabIndex        =   278
               Top             =   650
               Width           =   10800
            End
            Begin Threed.SSCommand CmdGravarVinculo 
               Height          =   285
               Left            =   60
               TabIndex        =   284
               Top             =   3600
               Width           =   10755
               _Version        =   65536
               _ExtentX        =   18971
               _ExtentY        =   503
               _StockProps     =   78
               Caption         =   "CLICK AQUI PARA GRAVAR DEFINITIVAMENTE NO CADASTRO DE PRODUTOS"
               ForeColor       =   8388736
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               BevelWidth      =   3
            End
            Begin VB.Label Label6 
               BackColor       =   &H00800000&
               BorderStyle     =   1  'Fixed Single
               Caption         =   " NOME                                              CÓDIGO  VINCULO  GRUPO CLFM ESP GRUPO  ST   CUSTO"
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   285
               Index           =   1
               Left            =   30
               TabIndex        =   283
               Top             =   390
               Width           =   10800
            End
            Begin VB.Label Label4 
               Alignment       =   2  'Center
               BackColor       =   &H000080FF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "PRODUTOS A VINCULAR PERTENCENTE AO MESMO GRUPO"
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
               Left            =   30
               TabIndex        =   282
               Top             =   2400
               Width           =   10800
            End
            Begin VB.Label Label1 
               BackColor       =   &H00800000&
               BorderStyle     =   1  'Fixed Single
               Caption         =   " NOME                                              CÓDIGO  VINCULO  GRUPO CLFM ESP GRUPO  ST   CUSTO"
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   285
               Left            =   30
               TabIndex        =   281
               Top             =   2670
               Width           =   10800
            End
            Begin VB.Label Label3 
               Alignment       =   2  'Center
               BackColor       =   &H0000C000&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "PRODUTOS VINCULADOS"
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
               Left            =   30
               TabIndex        =   280
               Top             =   120
               Width           =   10800
            End
         End
         Begin Threed.SSFrame FraTabValidade 
            Height          =   3795
            Left            =   -74800
            TabIndex        =   57
            Top             =   400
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
            Begin VB.Frame FraValidadePrincipal 
               Caption         =   "FraValidadePrincipal"
               Height          =   3105
               Left            =   100
               TabIndex        =   268
               Top             =   120
               Width           =   10500
               Begin VB.Frame FraValidade 
                  Caption         =   "FraValidade"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   58
                  Top             =   150
                  Width           =   10300
                  Begin VB.HScrollBar ScrollValidade 
                     Height          =   255
                     LargeChange     =   1100
                     Left            =   2130
                     Max             =   6010
                     Min             =   60
                     SmallChange     =   600
                     TabIndex        =   62
                     Top             =   2340
                     Value           =   100
                     Width           =   7995
                  End
                  Begin VB.Frame FraValidadeBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   59
                     Top             =   2300
                     Width           =   950
                     Begin Threed.SSCommand CmdValidade 
                        Height          =   300
                        Index           =   0
                        Left            =   0
                        TabIndex        =   60
                        ToolTipText     =   "Incluir/Alterar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmCadProdutoEmpresa.frx":171A
                     End
                     Begin Threed.SSCommand CmdValidade 
                        Height          =   300
                        Index           =   2
                        Left            =   300
                        TabIndex        =   61
                        ToolTipText     =   "Igualar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        Caption         =   "="
                        ForeColor       =   32768
                        BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                           Name            =   "Arial"
                           Size            =   13.5
                           Charset         =   0
                           Weight          =   700
                           Underline       =   0   'False
                           Italic          =   0   'False
                           Strikethrough   =   0   'False
                        EndProperty
                        BevelWidth      =   0
                        Picture         =   "FrmCadProdutoEmpresa.frx":1A34
                     End
                  End
                  Begin VB.Frame FraValidadeBase 
                     Caption         =   "FraValidadeBase"
                     Height          =   2100
                     Left            =   500
                     TabIndex        =   63
                     Top             =   120
                     Width           =   9600
                     Begin VB.Frame FraValidadeNavega 
                        Caption         =   "FraValidadeNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   64
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridValidade 
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   65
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
                              DataField       =   "Validade"
                              Caption         =   "Validade"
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
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   900,284
                              EndProperty
                           EndProperty
                        End
                     End
                     Begin VB.Frame FraValidadeDados 
                        Caption         =   "                                                                                           FraValidadeDados"
                        Height          =   500
                        Left            =   200
                        TabIndex        =   66
                        Top             =   1500
                        Width           =   13300
                        Begin VB.TextBox TxtGridValidade 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   2
                           Left            =   930
                           TabIndex        =   69
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridValidade 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           Locked          =   -1  'True
                           TabIndex        =   68
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridValidade 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   360
                           TabIndex        =   67
                           Top             =   0
                           Width           =   280
                        End
                     End
                  End
                  Begin VB.CommandButton CmdValidadeFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":1A50
                     Style           =   1  'Graphical
                     TabIndex        =   70
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdValidadePrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":231A
                     Style           =   1  'Graphical
                     TabIndex        =   71
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdValidadeNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":2BE4
                     Style           =   1  'Graphical
                     TabIndex        =   72
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdValidadeLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":34AE
                     Style           =   1  'Graphical
                     TabIndex        =   73
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
               End
            End
         End
         Begin Threed.SSFrame FraTabMix 
            Height          =   3795
            Left            =   -74800
            TabIndex        =   74
            Top             =   400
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
            Begin VB.Frame FraMixPrincipal 
               Caption         =   "FraMixPrincipal"
               Height          =   3105
               Left            =   100
               TabIndex        =   75
               Top             =   120
               Width           =   10500
               Begin VB.Frame FraMix 
                  Caption         =   "FraMix"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   76
                  Top             =   150
                  Width           =   10300
                  Begin VB.HScrollBar ScrollMix 
                     Height          =   255
                     LargeChange     =   1100
                     Left            =   2130
                     Max             =   6010
                     Min             =   60
                     SmallChange     =   600
                     TabIndex        =   270
                     Top             =   2340
                     Value           =   100
                     Width           =   7995
                  End
                  Begin VB.Frame FraMixBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   77
                     Top             =   2300
                     Width           =   950
                     Begin Threed.SSCommand CmdMix 
                        Height          =   300
                        Index           =   0
                        Left            =   0
                        TabIndex        =   78
                        ToolTipText     =   "Incluir/Alterar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmCadProdutoEmpresa.frx":3D78
                     End
                     Begin Threed.SSCommand CmdMix 
                        Height          =   300
                        Index           =   2
                        Left            =   300
                        TabIndex        =   271
                        ToolTipText     =   "Igualar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        Caption         =   "="
                        ForeColor       =   32768
                        BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                           Name            =   "Arial"
                           Size            =   13.5
                           Charset         =   0
                           Weight          =   700
                           Underline       =   0   'False
                           Italic          =   0   'False
                           Strikethrough   =   0   'False
                        EndProperty
                        BevelWidth      =   0
                        Picture         =   "FrmCadProdutoEmpresa.frx":4092
                     End
                  End
                  Begin VB.Frame FraMixBase 
                     Caption         =   "FraMixBase"
                     Height          =   2100
                     Left            =   500
                     TabIndex        =   79
                     Top             =   120
                     Width           =   9600
                     Begin VB.Frame FraMixNavega 
                        Caption         =   "FraMixNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   269
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridMix 
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   81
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
                              DataField       =   "Mix"
                              Caption         =   "Mix"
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
                                 ColumnWidth     =   1995,024
                              EndProperty
                              BeginProperty Column02 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   404,787
                              EndProperty
                           EndProperty
                        End
                     End
                     Begin VB.Frame FraMixDados 
                        Caption         =   "                                                                                           FraMixDados"
                        Height          =   500
                        Left            =   200
                        TabIndex        =   82
                        Top             =   1500
                        Width           =   13300
                        Begin VB.TextBox TxtGridMix 
                           BackColor       =   &H80000018&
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
                           Index           =   2
                           Left            =   930
                           MaxLength       =   1
                           TabIndex        =   85
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridMix 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           Locked          =   -1  'True
                           TabIndex        =   84
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridMix 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   360
                           TabIndex        =   83
                           Top             =   0
                           Width           =   280
                        End
                     End
                  End
                  Begin VB.CommandButton CmdMixFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":40AE
                     Style           =   1  'Graphical
                     TabIndex        =   86
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdMixPrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":4978
                     Style           =   1  'Graphical
                     TabIndex        =   87
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdMixNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":5242
                     Style           =   1  'Graphical
                     TabIndex        =   88
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdMixLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":5B0C
                     Style           =   1  'Graphical
                     TabIndex        =   89
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
               End
            End
         End
         Begin Threed.SSFrame FraTabPromocao 
            Height          =   3795
            Left            =   -74800
            TabIndex        =   90
            Top             =   400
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
            Begin VB.ListBox ListaPromocaoAtiva 
               BackColor       =   &H80000018&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000C0&
               Height          =   384
               Left            =   5370
               TabIndex        =   285
               ToolTipText     =   "Atenção !!!   [Duplo Click]   Para Excluir a Promoção"
               Top             =   3360
               Width           =   5000
            End
            Begin VB.Frame FraPromocaoPrincipal 
               Caption         =   "FraPromocaoPrincipal"
               Height          =   3105
               Left            =   100
               TabIndex        =   91
               Top             =   100
               Width           =   10500
               Begin VB.Frame FraPromocao 
                  Caption         =   "FraPromocao"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   92
                  Top             =   120
                  Width           =   10300
                  Begin VB.HScrollBar ScrollPromocao 
                     Height          =   255
                     LargeChange     =   1100
                     Left            =   2670
                     Max             =   6010
                     Min             =   60
                     SmallChange     =   600
                     TabIndex        =   96
                     Top             =   2340
                     Value           =   100
                     Width           =   7455
                  End
                  Begin VB.Frame FraPromocaoBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   93
                     Top             =   2340
                     Width           =   1365
                     Begin Threed.SSCommand CmdPromocao 
                        Height          =   300
                        Index           =   0
                        Left            =   0
                        TabIndex        =   94
                        ToolTipText     =   "Incluir/Alterar este Item nesta Empresa e demais Vínculos"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmCadProdutoEmpresa.frx":63D6
                     End
                     Begin Threed.SSCommand CmdPromocao 
                        Height          =   300
                        Index           =   1
                        Left            =   300
                        TabIndex        =   95
                        ToolTipText     =   "Incluir/Alterar este Item em todas as Empresas e demais Vínculos"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        Caption         =   "="
                        ForeColor       =   32768
                        BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                           Name            =   "Arial"
                           Size            =   13.5
                           Charset         =   0
                           Weight          =   700
                           Underline       =   0   'False
                           Italic          =   0   'False
                           Strikethrough   =   0   'False
                        EndProperty
                        BevelWidth      =   0
                        Picture         =   "FrmCadProdutoEmpresa.frx":66F0
                     End
                     Begin Threed.SSCommand CmdPromocao 
                        Height          =   300
                        Index           =   2
                        Left            =   600
                        TabIndex        =   290
                        ToolTipText     =   "Incluir/Altera Somente este Item nesta empresa - Não Ajusta para Sub-Items"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   1
                        Picture         =   "FrmCadProdutoEmpresa.frx":670C
                     End
                     Begin Threed.SSCommand CmdPromocao 
                        Height          =   300
                        Index           =   3
                        Left            =   900
                        TabIndex        =   291
                        ToolTipText     =   "Incluir/Altera Somente este Item em todas as Empresa - Não Ajusta para Sub-Items"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   1
                        Picture         =   "FrmCadProdutoEmpresa.frx":6CA6
                     End
                  End
                  Begin VB.Frame FraPromocaoBase 
                     Caption         =   "FraPromocaoBase"
                     Height          =   2100
                     Left            =   500
                     TabIndex        =   97
                     Top             =   120
                     Width           =   9600
                     Begin VB.Frame FraPromocaoNavega 
                        Caption         =   "FraPromocaoNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   98
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridPromocao 
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   99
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
                              DataField       =   "Inicio"
                              Caption         =   "Inicio"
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
                              DataField       =   "Final"
                              Caption         =   "Final"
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
                              DataField       =   "Promocao"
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
                           BeginProperty Column05 
                              DataField       =   "Usuario"
                              Caption         =   "Usuário"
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
                              DataField       =   "Ocorrencia"
                              Caption         =   "Ocorrência"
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
                                 ColumnWidth     =   1995,024
                              EndProperty
                              BeginProperty Column02 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column03 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column04 
                                 Alignment       =   1
                              EndProperty
                              BeginProperty Column05 
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   2129,953
                              EndProperty
                              BeginProperty Column06 
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   3000,189
                              EndProperty
                           EndProperty
                        End
                     End
                     Begin VB.Frame FraPromocaoDados 
                        Caption         =   "                                                                                           FraPromocaoDados"
                        BeginProperty Font 
                           Name            =   "Arial"
                           Size            =   8.25
                           Charset         =   178
                           Weight          =   400
                           Underline       =   0   'False
                           Italic          =   0   'False
                           Strikethrough   =   0   'False
                        EndProperty
                        Height          =   500
                        Left            =   200
                        TabIndex        =   100
                        Top             =   1500
                        Width           =   13300
                        Begin VB.TextBox TxtGridPromocao 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   5
                           Left            =   1800
                           TabIndex        =   106
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridPromocao 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   6
                           Left            =   2085
                           TabIndex        =   107
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridPromocao 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   4
                           Left            =   1500
                           TabIndex        =   105
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridPromocao 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   3
                           Left            =   1215
                           TabIndex        =   104
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridPromocao 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   2
                           Left            =   930
                           TabIndex        =   103
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridPromocao 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           Locked          =   -1  'True
                           TabIndex        =   102
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridPromocao 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   360
                           TabIndex        =   101
                           Top             =   0
                           Width           =   280
                        End
                     End
                  End
                  Begin VB.CommandButton CmdPromocaoFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":7240
                     Style           =   1  'Graphical
                     TabIndex        =   108
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdPromocaoPrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":7B0A
                     Style           =   1  'Graphical
                     TabIndex        =   109
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdPromocaoNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":83D4
                     Style           =   1  'Graphical
                     TabIndex        =   110
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdPromocaoLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":8C9E
                     Style           =   1  'Graphical
                     TabIndex        =   111
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
               End
            End
            Begin VB.Label Label7 
               Caption         =   "ATENÇÃO !!! AS INFORMAÇÕES DESTE MÓDULO SERÁ GRAVADO ON LINE ..."
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C00000&
               Height          =   405
               Left            =   150
               TabIndex        =   292
               Top             =   3270
               Width           =   3285
            End
            Begin VB.Label Label5 
               BackColor       =   &H000000C0&
               Caption         =   "   INICIO        TERMINO    VR.PROMOÇÃO  "
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   165
               Left            =   5370
               TabIndex        =   287
               Top             =   3210
               Width           =   4995
            End
            Begin VB.Label Label2 
               Alignment       =   2  'Center
               Caption         =   "PROMOÇÕES ATIVAS"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000C0&
               Height          =   480
               Left            =   3690
               TabIndex        =   286
               Top             =   3240
               Width           =   1650
            End
         End
         Begin Threed.SSFrame FraTabCusto 
            Height          =   3795
            Left            =   200
            TabIndex        =   112
            Top             =   400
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
            Begin VB.Frame FraCustoPrincipal 
               Caption         =   "FraCustoPrincipal"
               Height          =   3105
               Left            =   90
               TabIndex        =   113
               Top             =   120
               Width           =   10500
               Begin VB.Frame FraCusto 
                  Caption         =   "FraCusto"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   114
                  Top             =   150
                  Width           =   10300
                  Begin VB.ListBox ListaCusto 
                     BackColor       =   &H80000002&
                     Columns         =   7
                     BeginProperty Font 
                        Name            =   "Arial"
                        Size            =   6.75
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     ForeColor       =   &H80000005&
                     Height          =   270
                     Left            =   2160
                     Style           =   1  'Checkbox
                     TabIndex        =   288
                     ToolTipText     =   "Click aqui e use as setas <--   --> para navegar"
                     Top             =   2340
                     Width           =   7900
                  End
                  Begin VB.Frame FraCustoBase 
                     Caption         =   "FraCustoBase"
                     Height          =   2100
                     Left            =   500
                     TabIndex        =   119
                     Top             =   120
                     Width           =   9600
                     Begin VB.HScrollBar ScrollCusto 
                        Height          =   255
                        LargeChange     =   1100
                        Left            =   1710
                        Max             =   6010
                        Min             =   60
                        SmallChange     =   600
                        TabIndex        =   116
                        Top             =   1850
                        Value           =   100
                        Width           =   7900
                     End
                     Begin VB.Frame FraCustoNavega 
                        Caption         =   "FraCustoNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   120
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridCusto 
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   121
                           Top             =   250
                           Width           =   30000
                           _ExtentX        =   52917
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
                           ColumnCount     =   27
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
                              DataField       =   "ReposicaoCx"
                              Caption         =   "Repos Cx"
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
                              DataField       =   "ReposicaoUn"
                              Caption         =   "Repos Un"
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
                              DataField       =   "ReducaocustoBase"
                              Caption         =   "% Red"
                              BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                                 Type            =   1
                                 Format          =   "0,0"
                                 HaveTrueFalseNull=   0
                                 FirstDayOfWeek  =   0
                                 FirstWeekOfYear =   0
                                 LCID            =   1046
                                 SubFormatType   =   1
                              EndProperty
                           EndProperty
                           BeginProperty Column06 
                              DataField       =   "FreteTipo"
                              Caption         =   "FT"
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
                              DataField       =   "Frete"
                              Caption         =   "Frete"
                              BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                                 Type            =   1
                                 Format          =   "0,0"
                                 HaveTrueFalseNull=   0
                                 FirstDayOfWeek  =   0
                                 FirstWeekOfYear =   0
                                 LCID            =   1046
                                 SubFormatType   =   1
                              EndProperty
                           EndProperty
                           BeginProperty Column08 
                              DataField       =   "FreteValor"
                              Caption         =   "Frete Valor"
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
                           BeginProperty Column09 
                              DataField       =   "Ipi"
                              Caption         =   "Ipi"
                              BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                                 Type            =   1
                                 Format          =   "0,0"
                                 HaveTrueFalseNull=   0
                                 FirstDayOfWeek  =   0
                                 FirstWeekOfYear =   0
                                 LCID            =   1046
                                 SubFormatType   =   1
                              EndProperty
                           EndProperty
                           BeginProperty Column10 
                              DataField       =   "IpiValor"
                              Caption         =   "Ipi Valor"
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
                           BeginProperty Column11 
                              DataField       =   "Icms"
                              Caption         =   "Icms"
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
                              DataField       =   "IcmsValor"
                              Caption         =   "Impostos Vr."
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
                              DataField       =   "Desconto"
                              Caption         =   "Desc Fin "
                              BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                                 Type            =   1
                                 Format          =   "0,0"
                                 HaveTrueFalseNull=   0
                                 FirstDayOfWeek  =   0
                                 FirstWeekOfYear =   0
                                 LCID            =   1046
                                 SubFormatType   =   1
                              EndProperty
                           EndProperty
                           BeginProperty Column14 
                              DataField       =   "DescontoValor"
                              Caption         =   "Desc Fin Vr"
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
                           BeginProperty Column15 
                              DataField       =   "DescontoNf"
                              Caption         =   "%NF"
                              BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                                 Type            =   1
                                 Format          =   "0,0"
                                 HaveTrueFalseNull=   0
                                 FirstDayOfWeek  =   0
                                 FirstWeekOfYear =   0
                                 LCID            =   1046
                                 SubFormatType   =   1
                              EndProperty
                           EndProperty
                           BeginProperty Column16 
                              DataField       =   "DescontoMercadoria"
                              Caption         =   "%Merc"
                              BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                                 Type            =   1
                                 Format          =   "0,0"
                                 HaveTrueFalseNull=   0
                                 FirstDayOfWeek  =   0
                                 FirstWeekOfYear =   0
                                 LCID            =   1046
                                 SubFormatType   =   1
                              EndProperty
                           EndProperty
                           BeginProperty Column17 
                              DataField       =   "CustoFinal"
                              Caption         =   "Custo Final"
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
                           BeginProperty Column18 
                              DataField       =   "CustoComIcms"
                              Caption         =   "Custo Icms"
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
                           BeginProperty Column19 
                              DataField       =   "CustoPrazo"
                              Caption         =   "Custo Prazo"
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
                           BeginProperty Column20 
                              DataField       =   "CustoVista"
                              Caption         =   "Custo Vista"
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
                           BeginProperty Column21 
                              DataField       =   "CustoDevolucao"
                              Caption         =   "Custo Devol"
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
                           BeginProperty Column22 
                              DataField       =   "CustoTransferencia"
                              Caption         =   "Custo Transf"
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
                           BeginProperty Column23 
                              DataField       =   "Margem"
                              Caption         =   "Margem"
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
                           BeginProperty Column24 
                              DataField       =   "Venda"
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
                           BeginProperty Column25 
                              DataField       =   "Usuario"
                              Caption         =   "Usuário"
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
                           BeginProperty Column26 
                              DataField       =   "Operacional"
                              Caption         =   "Oper"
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
                                 ColumnWidth     =   404,787
                              EndProperty
                              BeginProperty Column01 
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1995,024
                              EndProperty
                              BeginProperty Column02 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column03 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column04 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column05 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   599,811
                              EndProperty
                              BeginProperty Column06 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   299,906
                              EndProperty
                              BeginProperty Column07 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   494,929
                              EndProperty
                              BeginProperty Column08 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column09 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   494,929
                              EndProperty
                              BeginProperty Column10 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column11 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   494,929
                              EndProperty
                              BeginProperty Column12 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column13 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   494,929
                              EndProperty
                              BeginProperty Column14 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column15 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   494,929
                              EndProperty
                              BeginProperty Column16 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   494,929
                              EndProperty
                              BeginProperty Column17 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column18 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column19 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column20 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column21 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column22 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column23 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   599,811
                              EndProperty
                              BeginProperty Column24 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column25 
                                 ColumnWidth     =   3000,189
                              EndProperty
                              BeginProperty Column26 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   599,811
                              EndProperty
                           EndProperty
                        End
                     End
                     Begin VB.Frame FraCustoDados 
                        Caption         =   "                                                                                           FraCustoDados"
                        Height          =   500
                        Left            =   200
                        TabIndex        =   122
                        Top             =   1500
                        Width           =   13300
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   26
                           Left            =   7830
                           Locked          =   -1  'True
                           TabIndex        =   149
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   25
                           Left            =   7530
                           Locked          =   -1  'True
                           TabIndex        =   148
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   24
                           Left            =   7215
                           TabIndex        =   147
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   23
                           Left            =   6930
                           TabIndex        =   146
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   22
                           Left            =   6645
                           TabIndex        =   145
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   21
                           Left            =   6360
                           TabIndex        =   144
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   20
                           Left            =   6075
                           TabIndex        =   143
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   19
                           Left            =   5790
                           TabIndex        =   142
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   18
                           Left            =   5505
                           TabIndex        =   141
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   17
                           Left            =   5220
                           TabIndex        =   140
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   16
                           Left            =   4935
                           TabIndex        =   139
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   15
                           Left            =   4650
                           TabIndex        =   138
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   14
                           Left            =   4365
                           TabIndex        =   137
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   13
                           Left            =   4080
                           TabIndex        =   136
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   12
                           Left            =   3795
                           TabIndex        =   135
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   11
                           Left            =   3510
                           TabIndex        =   134
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   10
                           Left            =   3225
                           TabIndex        =   133
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   9
                           Left            =   2940
                           TabIndex        =   132
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   8
                           Left            =   2670
                           TabIndex        =   131
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   7
                           Left            =   2370
                           TabIndex        =   130
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   6
                           Left            =   2085
                           TabIndex        =   129
                           ToolTipText     =   "(0) %     (1) Valor      (2) Peso       (3) Embalagem"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   5
                           Left            =   1800
                           TabIndex        =   128
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   4
                           Left            =   1515
                           Locked          =   -1  'True
                           TabIndex        =   127
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   3
                           Left            =   1230
                           TabIndex        =   126
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   2
                           Left            =   930
                           Locked          =   -1  'True
                           TabIndex        =   125
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           Locked          =   -1  'True
                           TabIndex        =   124
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCusto 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   360
                           TabIndex        =   123
                           Top             =   0
                           Width           =   280
                        End
                     End
                  End
                  Begin VB.Frame FraCustoBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   115
                     Top             =   2300
                     Width           =   950
                     Begin Threed.SSCommand CmdCusto 
                        Height          =   300
                        Index           =   0
                        Left            =   0
                        TabIndex        =   117
                        ToolTipText     =   "Incluir/Alterar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmCadProdutoEmpresa.frx":9568
                     End
                     Begin Threed.SSCommand CmdCusto 
                        Height          =   300
                        Index           =   2
                        Left            =   300
                        TabIndex        =   118
                        ToolTipText     =   "Igualar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        Caption         =   "="
                        ForeColor       =   32768
                        BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                           Name            =   "Arial"
                           Size            =   13.5
                           Charset         =   0
                           Weight          =   700
                           Underline       =   0   'False
                           Italic          =   0   'False
                           Strikethrough   =   0   'False
                        EndProperty
                        BevelWidth      =   0
                        Picture         =   "FrmCadProdutoEmpresa.frx":9882
                     End
                  End
                  Begin VB.CommandButton CmdCustoFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":989E
                     Style           =   1  'Graphical
                     TabIndex        =   150
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdCustoPrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":A168
                     Style           =   1  'Graphical
                     TabIndex        =   151
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdCustoNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":AA32
                     Style           =   1  'Graphical
                     TabIndex        =   152
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdCustoLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":B2FC
                     Style           =   1  'Graphical
                     TabIndex        =   153
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
               End
            End
            Begin Threed.SSCommand CmdCadProdutoFix 
               Height          =   552
               Left            =   9864
               TabIndex        =   293
               ToolTipText     =   "Cadastro de Agendamento de Custos"
               Top             =   3240
               Width           =   540
               _Version        =   65536
               _ExtentX        =   952
               _ExtentY        =   988
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmCadProdutoEmpresa.frx":BBC6
            End
         End
         Begin Threed.SSFrame FraTabArmazenagem 
            Height          =   3795
            Left            =   -74800
            TabIndex        =   173
            Top             =   400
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
            Begin VB.Frame FraArmazenagemPrincipal 
               Caption         =   "FraArmazenagemPrincipal"
               Height          =   3105
               Left            =   100
               TabIndex        =   174
               Top             =   100
               Width           =   10500
               Begin VB.Frame FraArmazenagem 
                  Caption         =   "FraArmazenagem"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   175
                  Top             =   150
                  Width           =   10300
                  Begin VB.HScrollBar ScrollArmazenagem 
                     Height          =   255
                     LargeChange     =   1100
                     Left            =   2130
                     Max             =   6010
                     Min             =   60
                     SmallChange     =   600
                     TabIndex        =   179
                     Top             =   2340
                     Value           =   100
                     Width           =   7995
                  End
                  Begin VB.Frame FraArmazenagemBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   176
                     Top             =   2300
                     Width           =   950
                     Begin Threed.SSCommand CmdArmazenagem 
                        Height          =   300
                        Index           =   0
                        Left            =   0
                        TabIndex        =   177
                        ToolTipText     =   "Incluir/Alterar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmCadProdutoEmpresa.frx":BEE0
                     End
                     Begin Threed.SSCommand CmdArmazenagem 
                        Height          =   300
                        Index           =   2
                        Left            =   300
                        TabIndex        =   178
                        ToolTipText     =   "Igualar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        Caption         =   "="
                        ForeColor       =   32768
                        BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                           Name            =   "Arial"
                           Size            =   13.5
                           Charset         =   0
                           Weight          =   700
                           Underline       =   0   'False
                           Italic          =   0   'False
                           Strikethrough   =   0   'False
                        EndProperty
                        BevelWidth      =   0
                        Picture         =   "FrmCadProdutoEmpresa.frx":C1FA
                     End
                  End
                  Begin VB.Frame FraArmazenagemBase 
                     Caption         =   "FraArmazenagemBase"
                     Height          =   2100
                     Left            =   500
                     TabIndex        =   180
                     Top             =   120
                     Width           =   9600
                     Begin VB.Frame FraArmazenagemNavega 
                        Caption         =   "FraArmazenagemNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   186
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridArmazenagem 
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   187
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
                           BeginProperty Column03 
                              DataField       =   "Armazenagem"
                              Caption         =   "Armazenagem"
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
                                 ColumnWidth     =   1995,024
                              EndProperty
                              BeginProperty Column02 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   599,811
                              EndProperty
                              BeginProperty Column03 
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   3600
                              EndProperty
                           EndProperty
                        End
                     End
                     Begin VB.Frame FraArmazenagemDados 
                        Caption         =   "                                                                                           FraArmazenagemDados"
                        Height          =   500
                        Left            =   200
                        TabIndex        =   181
                        Top             =   1500
                        Width           =   13300
                        Begin VB.TextBox TxtGridArmazenagem 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   3
                           Left            =   1200
                           Locked          =   -1  'True
                           TabIndex        =   185
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridArmazenagem 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   2
                           Left            =   930
                           TabIndex        =   184
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridArmazenagem 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           Locked          =   -1  'True
                           TabIndex        =   183
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridArmazenagem 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   360
                           TabIndex        =   182
                           Top             =   0
                           Width           =   280
                        End
                     End
                  End
                  Begin VB.CommandButton CmdArmazenagemFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":C216
                     Style           =   1  'Graphical
                     TabIndex        =   188
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdArmazenagemPrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":CAE0
                     Style           =   1  'Graphical
                     TabIndex        =   189
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdArmazenagemNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":D3AA
                     Style           =   1  'Graphical
                     TabIndex        =   190
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdArmazenagemLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":DC74
                     Style           =   1  'Graphical
                     TabIndex        =   191
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
               End
            End
         End
         Begin Threed.SSFrame FraTabDemanda 
            Height          =   3795
            Left            =   -74800
            TabIndex        =   192
            Top             =   400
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
            Begin VB.Frame FraDemandaPrincipal 
               Caption         =   "FraDemandaPrincipal"
               Height          =   3105
               Left            =   100
               TabIndex        =   194
               Top             =   120
               Width           =   10500
               Begin VB.Frame FraDemanda 
                  Caption         =   "FraDemanda"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   195
                  Top             =   150
                  Width           =   10300
                  Begin VB.HScrollBar ScrollDemanda 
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
                  Begin VB.Frame FraDemandaBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   196
                     Top             =   2300
                     Width           =   950
                     Begin Threed.SSCommand CmdDemanda 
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
                        Picture         =   "FrmCadProdutoEmpresa.frx":E53E
                     End
                     Begin Threed.SSCommand CmdDemanda 
                        Height          =   300
                        Index           =   2
                        Left            =   300
                        TabIndex        =   198
                        ToolTipText     =   "Igualar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        Caption         =   "="
                        ForeColor       =   32768
                        BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                           Name            =   "Arial"
                           Size            =   13.5
                           Charset         =   0
                           Weight          =   700
                           Underline       =   0   'False
                           Italic          =   0   'False
                           Strikethrough   =   0   'False
                        EndProperty
                        BevelWidth      =   0
                        Picture         =   "FrmCadProdutoEmpresa.frx":E858
                     End
                  End
                  Begin VB.Frame FraDemandaBase 
                     Caption         =   "FraDemandaBase"
                     Height          =   2100
                     Left            =   500
                     TabIndex        =   200
                     Top             =   120
                     Width           =   9600
                     Begin VB.Frame FraDemandaNavega 
                        Caption         =   "FraDemandaNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   201
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridDemanda 
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   202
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
                           ColumnCount     =   20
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
                              DataField       =   "Media"
                              Caption         =   "Média/Intelig"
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
                              DataField       =   "Trimestral"
                              Caption         =   "Trimestral"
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
                              DataField       =   "Anual"
                              Caption         =   "Anual"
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
                           BeginProperty Column05 
                              DataField       =   "Minimo"
                              Caption         =   "Mínimo"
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
                           BeginProperty Column06 
                              DataField       =   "Maximo"
                              Caption         =   "Maximo"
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
                           BeginProperty Column07 
                              DataField       =   "Seguranca"
                              Caption         =   "Segurança"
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
                           BeginProperty Column08 
                              DataField       =   "Mes01"
                              Caption         =   "Mes 01"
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
                           BeginProperty Column09 
                              DataField       =   "Mes02"
                              Caption         =   "Mes 02"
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
                           BeginProperty Column10 
                              DataField       =   "Mes03"
                              Caption         =   "Mes 03"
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
                           BeginProperty Column11 
                              DataField       =   "Mes04"
                              Caption         =   "Mes 04"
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
                           BeginProperty Column12 
                              DataField       =   "Mes05"
                              Caption         =   "Mes 05"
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
                           BeginProperty Column13 
                              DataField       =   "Mes06"
                              Caption         =   "Mes 06"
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
                           BeginProperty Column14 
                              DataField       =   "Mes07"
                              Caption         =   "Mes 07"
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
                           BeginProperty Column15 
                              DataField       =   "Mes08"
                              Caption         =   "Mes 08"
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
                           BeginProperty Column16 
                              DataField       =   "Mes09"
                              Caption         =   "Mes 09"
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
                           BeginProperty Column17 
                              DataField       =   "Mes10"
                              Caption         =   "Mes 10"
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
                           BeginProperty Column18 
                              DataField       =   "Mes11"
                              Caption         =   "Mes 11"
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
                           BeginProperty Column19 
                              DataField       =   "Mes12"
                              Caption         =   "Mes 12"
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
                                 ColumnWidth     =   404,787
                              EndProperty
                              BeginProperty Column01 
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1995,024
                              EndProperty
                              BeginProperty Column02 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column03 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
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
                                 ColumnWidth     =   1005,165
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
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column17 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column18 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column19 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                           EndProperty
                        End
                     End
                     Begin VB.Frame FraDemandaDados 
                        Caption         =   $"FrmCadProdutoEmpresa.frx":E874
                        Height          =   500
                        Left            =   200
                        TabIndex        =   203
                        Top             =   1500
                        Width           =   13300
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   19
                           Left            =   5820
                           Locked          =   -1  'True
                           TabIndex        =   223
                           ToolTipText     =   "Gerado pela Análise de Demanda de Estoques"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   18
                           Left            =   5535
                           Locked          =   -1  'True
                           TabIndex        =   222
                           ToolTipText     =   "Gerado pela Análise de Demanda de Estoques"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   17
                           Left            =   5250
                           Locked          =   -1  'True
                           TabIndex        =   221
                           ToolTipText     =   "Gerado pela Análise de Demanda de Estoques"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   16
                           Left            =   4950
                           Locked          =   -1  'True
                           TabIndex        =   220
                           ToolTipText     =   "Gerado pela Análise de Demanda de Estoques"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   15
                           Left            =   4665
                           Locked          =   -1  'True
                           TabIndex        =   219
                           ToolTipText     =   "Gerado pela Análise de Demanda de Estoques"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   14
                           Left            =   4380
                           Locked          =   -1  'True
                           TabIndex        =   218
                           ToolTipText     =   "Gerado pela Análise de Demanda de Estoques"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   13
                           Left            =   4080
                           Locked          =   -1  'True
                           TabIndex        =   217
                           ToolTipText     =   "Gerado pela Análise de Demanda de Estoques"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   12
                           Left            =   3795
                           Locked          =   -1  'True
                           TabIndex        =   216
                           ToolTipText     =   "Gerado pela Análise de Demanda de Estoques"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   11
                           Left            =   3510
                           Locked          =   -1  'True
                           TabIndex        =   215
                           ToolTipText     =   "Gerado pela Análise de Demanda de Estoques"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   10
                           Left            =   3210
                           Locked          =   -1  'True
                           TabIndex        =   214
                           ToolTipText     =   "Gerado pela Análise de Demanda de Estoques"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   9
                           Left            =   2925
                           Locked          =   -1  'True
                           TabIndex        =   213
                           ToolTipText     =   "Gerado pela Análise de Demanda de Estoques"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   8
                           Left            =   2640
                           Locked          =   -1  'True
                           TabIndex        =   212
                           ToolTipText     =   "Gerado pela Análise de Demanda de Estoques"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   5
                           Left            =   1770
                           Locked          =   -1  'True
                           TabIndex        =   209
                           ToolTipText     =   "Calculada pela Ultima Análise de Vendas - Sistema de Compras ou pela Análise de Saídas do Estoque"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   6
                           Left            =   2055
                           Locked          =   -1  'True
                           TabIndex        =   210
                           ToolTipText     =   "Calculada pela Ultima Análise de Vendas - Sistema de Compras ou pela Análise de Saídas do Estoque"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   7
                           Left            =   2340
                           TabIndex        =   211
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   4
                           Left            =   1500
                           Locked          =   -1  'True
                           TabIndex        =   208
                           ToolTipText     =   "Gerado pela Análise de Demanda de Estoques"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   3
                           Left            =   1215
                           Locked          =   -1  'True
                           TabIndex        =   207
                           ToolTipText     =   "Gerado pela Análise de Demanda de Estoques"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   2
                           Left            =   930
                           Locked          =   -1  'True
                           TabIndex        =   206
                           ToolTipText     =   "Calculada pela Ultima Análise de Vendas - Sistema de Compras ou pela Análise de Saídas do Estoque"
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           Locked          =   -1  'True
                           TabIndex        =   205
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridDemanda 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   360
                           TabIndex        =   204
                           Top             =   0
                           Width           =   280
                        End
                     End
                  End
                  Begin VB.CommandButton CmdDemandaFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":E90F
                     Style           =   1  'Graphical
                     TabIndex        =   224
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdDemandaPrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":F1D9
                     Style           =   1  'Graphical
                     TabIndex        =   225
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdDemandaNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":FAA3
                     Style           =   1  'Graphical
                     TabIndex        =   226
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdDemandaLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":1036D
                     Style           =   1  'Graphical
                     TabIndex        =   227
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
               End
            End
            Begin VB.Label LblMinMaxCalc 
               AutoSize        =   -1  'True
               Caption         =   "Estoques Mínimo e Máximo NÃO CALCULADO pelo Sistema"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000C0&
               Height          =   195
               Left            =   3180
               TabIndex        =   298
               Top             =   3360
               Width           =   4620
            End
         End
         Begin Threed.SSFrame FraTabCadastro 
            Height          =   3795
            Left            =   -74800
            TabIndex        =   2
            Top             =   400
            Width           =   10500
            _Version        =   65536
            _ExtentX        =   18521
            _ExtentY        =   6703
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
            Begin VB.TextBox TxtTabelado 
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
               Left            =   7530
               MaxLength       =   1
               TabIndex        =   29
               ToolTipText     =   "Marcar se o preço for fixo pelo fabricante ou governo"
               Top             =   1920
               Width           =   250
            End
            Begin VB.TextBox TxtCodigo 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   100
               MaxLength       =   8
               TabIndex        =   4
               Top             =   315
               Width           =   1000
            End
            Begin VB.TextBox TxtClasse 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   3015
               MaxLength       =   5
               TabIndex        =   13
               ToolTipText     =   "Classificar de Acordo com a Linhas de Produto"
               Top             =   420
               Width           =   675
            End
            Begin VB.TextBox TxtGrupo 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   3015
               MaxLength       =   5
               TabIndex        =   16
               Tag             =   "Grupo de Produtos ou Grupo de Fabricantes"
               Top             =   720
               Width           =   735
            End
            Begin VB.TextBox TxtEspecificacao 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   3015
               MaxLength       =   3
               TabIndex        =   19
               Tag             =   "Especificações o Setores de  Utilização"
               Top             =   1020
               Width           =   735
            End
            Begin VB.TextBox TxtReferencia 
               Alignment       =   2  'Center
               ForeColor       =   &H00800080&
               Height          =   285
               Left            =   3015
               MaxLength       =   15
               TabIndex        =   22
               ToolTipText     =   "Grupo de Bens e Serviços ou Código Basico de Fabricação"
               Top             =   1320
               Width           =   1835
            End
            Begin VB.TextBox TxtUnidade 
               Alignment       =   2  'Center
               ForeColor       =   &H000000C0&
               Height          =   285
               Left            =   9870
               MaxLength       =   2
               TabIndex        =   25
               Top             =   1320
               Width           =   400
            End
            Begin VB.TextBox TxtCadastro 
               Alignment       =   2  'Center
               ForeColor       =   &H00000080&
               Height          =   285
               Left            =   100
               MaxLength       =   10
               TabIndex        =   8
               Top             =   1215
               Width           =   1200
            End
            Begin VB.TextBox TxtAtivo 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   825
               MaxLength       =   1
               TabIndex        =   6
               ToolTipText     =   "Desmarcar para produtos fora de linha"
               Top             =   720
               Width           =   270
            End
            Begin VB.TextBox TxtEspecie 
               Alignment       =   2  'Center
               Enabled         =   0   'False
               Height          =   285
               Left            =   3015
               MaxLength       =   5
               TabIndex        =   10
               ToolTipText     =   "Classificar de Acordo com a Linhas de Produto"
               Top             =   120
               Width           =   375
            End
            Begin VB.TextBox TxtCreditoPisPer 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   7440
               MaxLength       =   9
               TabIndex        =   54
               Top             =   3450
               Width           =   1080
            End
            Begin VB.TextBox TxtCreditoCofinsPer 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   9240
               MaxLength       =   9
               TabIndex        =   56
               Top             =   3450
               Width           =   1080
            End
            Begin VB.TextBox TxtConversorFator 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   3435
               LinkItem        =   "2400"
               MaxLength       =   13
               TabIndex        =   49
               Top             =   3450
               Width           =   1603
            End
            Begin VB.TextBox TxtCompraFator 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1410
               LinkItem        =   "2400"
               MaxLength       =   13
               TabIndex        =   47
               Top             =   3450
               Width           =   1603
            End
            Begin VB.TextBox TxtConversorUnidade 
               Alignment       =   2  'Center
               ForeColor       =   &H000000C0&
               Height          =   285
               Left            =   5040
               MaxLength       =   2
               TabIndex        =   50
               Top             =   3450
               Width           =   400
            End
            Begin VB.TextBox TxtNome 
               Height          =   285
               Left            =   900
               MaxLength       =   40
               TabIndex        =   27
               Top             =   1900
               Width           =   4735
            End
            Begin VB.TextBox TxtNomeReduzido 
               Height          =   285
               Left            =   900
               MaxLength       =   20
               TabIndex        =   31
               Top             =   2200
               Width           =   2800
            End
            Begin VB.TextBox TxtNomeComplementar 
               Height          =   615
               Left            =   900
               MaxLength       =   255
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   45
               Top             =   2800
               Width           =   9435
            End
            Begin VB.TextBox TxtCapacidade 
               Height          =   285
               Left            =   6000
               MaxLength       =   15
               TabIndex        =   34
               Top             =   2200
               Width           =   1800
            End
            Begin VB.TextBox TxtEan 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   8550
               MaxLength       =   13
               TabIndex        =   38
               Top             =   2200
               Width           =   1750
            End
            Begin VB.TextBox TxtDum14 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   8550
               MaxLength       =   14
               TabIndex        =   36
               Top             =   1900
               Width           =   1750
            End
            Begin VB.TextBox TxtEan13 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   8550
               MaxLength       =   13
               TabIndex        =   43
               Top             =   2500
               Width           =   1750
            End
            Begin VB.TextBox TxtVinculo 
               Alignment       =   2  'Center
               ForeColor       =   &H00004000&
               Height          =   285
               Left            =   900
               MaxLength       =   7
               TabIndex        =   40
               Top             =   2500
               Width           =   1000
            End
            Begin VB.Label Label44 
               AutoSize        =   -1  'True
               Caption         =   "&Tabelado/Cipado :"
               Height          =   210
               Left            =   6000
               TabIndex        =   28
               Top             =   1920
               Width           =   1290
            End
            Begin VB.Label LblCodigo 
               AutoSize        =   -1  'True
               Caption         =   "&Código :"
               Height          =   210
               Left            =   105
               TabIndex        =   3
               Top             =   120
               Width           =   585
            End
            Begin VB.Label LblEspecieDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   3390
               TabIndex        =   11
               Top             =   120
               Width           =   6870
            End
            Begin VB.Label LblClasse 
               AutoSize        =   -1  'True
               Caption         =   "Classe/Fam :"
               Height          =   210
               Left            =   1785
               TabIndex        =   12
               Top             =   420
               Width           =   930
            End
            Begin VB.Label LblClasseDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   3690
               TabIndex        =   14
               Top             =   420
               Width           =   6585
            End
            Begin VB.Label LblGrupo 
               AutoSize        =   -1  'True
               Caption         =   "Grupo/Fabr  :"
               Height          =   210
               Left            =   1785
               TabIndex        =   15
               Top             =   720
               Width           =   960
            End
            Begin VB.Label LblGrupoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   3780
               TabIndex        =   17
               Top             =   720
               Width           =   6495
            End
            Begin VB.Label LblEspecificacao 
               AutoSize        =   -1  'True
               Caption         =   "Especif/Setor :"
               Height          =   210
               Left            =   1785
               TabIndex        =   18
               Top             =   1020
               Width           =   1065
            End
            Begin VB.Label LblEspecificacaoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   3780
               TabIndex        =   20
               Top             =   1020
               Width           =   6495
            End
            Begin VB.Label LblReferencia 
               AutoSize        =   -1  'True
               Caption         =   "Referência :"
               Height          =   210
               Left            =   1785
               TabIndex        =   21
               Top             =   1320
               Width           =   885
            End
            Begin VB.Label LblUnidade 
               AutoSize        =   -1  'True
               Caption         =   "Un :"
               Height          =   210
               Left            =   9525
               TabIndex        =   24
               Top             =   1320
               Width           =   285
            End
            Begin VB.Label LblCadastro 
               AutoSize        =   -1  'True
               Caption         =   "&Cadastro :"
               Height          =   210
               Left            =   105
               TabIndex        =   7
               Top             =   1020
               Width           =   750
            End
            Begin VB.Label Label32 
               AutoSize        =   -1  'True
               Caption         =   "Ativo:"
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
               Height          =   210
               Left            =   105
               TabIndex        =   5
               Top             =   720
               Width           =   465
            End
            Begin VB.Label LblReferenciaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               ForeColor       =   &H00800080&
               Height          =   285
               Left            =   4875
               TabIndex        =   23
               Top             =   1320
               Width           =   4605
            End
            Begin VB.Label Label38 
               AutoSize        =   -1  'True
               Caption         =   "Especie :"
               Height          =   210
               Left            =   1785
               TabIndex        =   9
               Top             =   120
               Width           =   660
            End
            Begin VB.Label LblIcms 
               Alignment       =   2  'Center
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   255
               Left            =   6500
               TabIndex        =   52
               Top             =   3450
               Width           =   525
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "Icms Venda :"
               Height          =   210
               Index           =   0
               Left            =   5505
               TabIndex        =   51
               Top             =   3495
               Width           =   945
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   " PIS :"
               Height          =   210
               Index           =   3
               Left            =   6990
               TabIndex        =   53
               Top             =   3495
               Width           =   360
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "COFINS :"
               Height          =   210
               Index           =   4
               Left            =   8550
               TabIndex        =   55
               Top             =   3495
               Width           =   645
            End
            Begin VB.Label LblUnConversor 
               Alignment       =   2  'Center
               BackColor       =   &H000000C0&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000005&
               Height          =   285
               Left            =   3000
               TabIndex        =   48
               Top             =   3450
               Width           =   375
            End
            Begin VB.Label LblConversorFator 
               AutoSize        =   -1  'True
               Caption         =   "Con&versor:"
               Height          =   210
               Left            =   105
               TabIndex        =   46
               Top             =   3450
               Width           =   810
            End
            Begin VB.Label LblNome 
               AutoSize        =   -1  'True
               Caption         =   "&Nome :"
               Height          =   210
               Left            =   105
               TabIndex        =   26
               Top             =   1905
               Width           =   495
            End
            Begin VB.Label LblNomeReduzido 
               AutoSize        =   -1  'True
               Caption         =   "&Reduzida :"
               Height          =   210
               Left            =   105
               TabIndex        =   30
               Top             =   2205
               Width           =   765
            End
            Begin VB.Label LblNomeComplementar 
               Caption         =   "&Descrição: "
               Height          =   195
               Left            =   100
               TabIndex        =   44
               Top             =   2800
               Width           =   810
            End
            Begin VB.Label LblCapacidade 
               AutoSize        =   -1  'True
               Caption         =   "Capacidade/Validade :"
               Height          =   210
               Left            =   4050
               TabIndex        =   33
               Top             =   2205
               Width           =   1620
            End
            Begin VB.Label LblEan 
               AutoSize        =   -1  'True
               Caption         =   "&Ean:"
               Height          =   210
               Left            =   7950
               TabIndex        =   37
               Top             =   2205
               Width           =   315
            End
            Begin VB.Label LblDum14 
               AutoSize        =   -1  'True
               Caption         =   "Dum1&4 :"
               Height          =   210
               Left            =   7950
               TabIndex        =   35
               Top             =   1905
               Width           =   585
            End
            Begin VB.Label Label15 
               AutoSize        =   -1  'True
               Caption         =   "&Ean13:"
               Height          =   210
               Left            =   7950
               TabIndex        =   42
               Top             =   2505
               Width           =   495
            End
            Begin VB.Label LblVinculoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               ForeColor       =   &H00004000&
               Height          =   285
               Left            =   1935
               TabIndex        =   41
               Top             =   2505
               Width           =   5850
            End
            Begin VB.Label LblVinculo 
               AutoSize        =   -1  'True
               Caption         =   "&Vinculo :"
               Height          =   210
               Left            =   105
               TabIndex        =   39
               Top             =   2505
               Width           =   630
            End
         End
         Begin Threed.SSFrame FraTabCampanha 
            Height          =   3795
            Left            =   -74800
            TabIndex        =   193
            Top             =   400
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
            Begin VB.Frame FraCampanhaPrincipal 
               Caption         =   "FraCampanhaPrincipal"
               Height          =   3105
               Left            =   100
               TabIndex        =   228
               Top             =   120
               Width           =   10500
               Begin VB.Frame FraCampanha 
                  Caption         =   "FraCampanha"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   229
                  Top             =   150
                  Width           =   10300
                  Begin VB.HScrollBar ScrollCampanha 
                     Height          =   255
                     LargeChange     =   1100
                     Left            =   2130
                     Max             =   6010
                     Min             =   60
                     SmallChange     =   600
                     TabIndex        =   233
                     Top             =   2340
                     Value           =   100
                     Width           =   7995
                  End
                  Begin VB.Frame FraCampanhaBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   230
                     Top             =   2300
                     Width           =   950
                     Begin Threed.SSCommand CmdCampanha 
                        Height          =   300
                        Index           =   0
                        Left            =   0
                        TabIndex        =   231
                        ToolTipText     =   "Incluir/Alterar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmCadProdutoEmpresa.frx":10C37
                     End
                     Begin Threed.SSCommand CmdCampanha 
                        Height          =   300
                        Index           =   2
                        Left            =   300
                        TabIndex        =   232
                        ToolTipText     =   "Igualar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        Caption         =   "="
                        ForeColor       =   32768
                        BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                           Name            =   "Arial"
                           Size            =   13.5
                           Charset         =   0
                           Weight          =   700
                           Underline       =   0   'False
                           Italic          =   0   'False
                           Strikethrough   =   0   'False
                        EndProperty
                        BevelWidth      =   0
                        Picture         =   "FrmCadProdutoEmpresa.frx":10F51
                     End
                  End
                  Begin VB.Frame FraCampanhaBase 
                     Caption         =   "FraCampanhaBase"
                     Height          =   2100
                     Left            =   500
                     TabIndex        =   234
                     Top             =   120
                     Width           =   9600
                     Begin VB.Frame FraCampanhaNavega 
                        Caption         =   "FraCampanhaNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   235
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridCampanha 
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   236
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
                              DataField       =   "Inicio"
                              Caption         =   "Inicio"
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
                              DataField       =   "Final"
                              Caption         =   "Final"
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
                              DataField       =   "Quantidade"
                              Caption         =   "Quantidade"
                              BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                                 Type            =   1
                                 Format          =   "0,"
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
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column03 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column04 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                           EndProperty
                        End
                     End
                     Begin VB.Frame FraCampanhaDados 
                        Caption         =   "                                                                                           FraCampanhaDados"
                        Height          =   500
                        Left            =   200
                        TabIndex        =   237
                        Top             =   1500
                        Width           =   13300
                        Begin VB.TextBox TxtGridCampanha 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   4
                           Left            =   1500
                           TabIndex        =   242
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCampanha 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   3
                           Left            =   1215
                           TabIndex        =   241
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCampanha 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   2
                           Left            =   930
                           TabIndex        =   240
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCampanha 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           Locked          =   -1  'True
                           TabIndex        =   239
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCampanha 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   360
                           TabIndex        =   238
                           Top             =   0
                           Width           =   280
                        End
                     End
                  End
                  Begin VB.CommandButton CmdCampanhaFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":10F6D
                     Style           =   1  'Graphical
                     TabIndex        =   243
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdCampanhaPrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":11837
                     Style           =   1  'Graphical
                     TabIndex        =   244
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdCampanhaNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":12101
                     Style           =   1  'Graphical
                     TabIndex        =   245
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdCampanhaLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":129CB
                     Style           =   1  'Graphical
                     TabIndex        =   246
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
               End
            End
         End
         Begin Threed.SSFrame FraTabPraticado 
            Height          =   3795
            Left            =   -74800
            TabIndex        =   154
            Top             =   400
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
            Begin VB.TextBox TxtPromocao 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1995
               MaxLength       =   9
               TabIndex        =   295
               ToolTipText     =   "Preço para pratica de Atacado ou Promoção Exclusiva"
               Top             =   3390
               Width           =   1080
            End
            Begin VB.TextBox TxtCoefPreco 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   8745
               TabIndex        =   297
               ToolTipText     =   "Informe um fator que será multiplicado no Praticado para Segundo Preço em Pdv (Ex.Bebida Gelada)"
               Top             =   3330
               Width           =   1080
            End
            Begin VB.Frame FraPraticadoPrincipal 
               Caption         =   "FraPraticadoPrincipal"
               Height          =   3105
               Left            =   100
               TabIndex        =   155
               Top             =   120
               Width           =   10500
               Begin VB.Frame FraPraticado 
                  Caption         =   "FraPraticado"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   156
                  Top             =   150
                  Width           =   10300
                  Begin VB.HScrollBar ScrollPraticado 
                     Height          =   255
                     LargeChange     =   1100
                     Left            =   2130
                     Max             =   6010
                     Min             =   60
                     SmallChange     =   600
                     TabIndex        =   160
                     Top             =   2340
                     Value           =   100
                     Width           =   7995
                  End
                  Begin VB.Frame FraPraticadoBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   157
                     Top             =   2300
                     Width           =   950
                     Begin Threed.SSCommand CmdPraticado 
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
                        Picture         =   "FrmCadProdutoEmpresa.frx":13295
                     End
                     Begin Threed.SSCommand CmdPraticado 
                        Height          =   300
                        Index           =   2
                        Left            =   300
                        TabIndex        =   159
                        ToolTipText     =   "Igualar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        Caption         =   "="
                        ForeColor       =   32768
                        BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                           Name            =   "Arial"
                           Size            =   13.5
                           Charset         =   0
                           Weight          =   700
                           Underline       =   0   'False
                           Italic          =   0   'False
                           Strikethrough   =   0   'False
                        EndProperty
                        BevelWidth      =   0
                        Picture         =   "FrmCadProdutoEmpresa.frx":135AF
                     End
                  End
                  Begin VB.Frame FraPraticadoBase 
                     Caption         =   "FraPraticadoBase"
                     Height          =   2100
                     Left            =   500
                     TabIndex        =   161
                     Top             =   120
                     Width           =   9600
                     Begin VB.Frame FraPraticadoNavega 
                        Caption         =   "FraPraticadoNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   162
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridPraticado 
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   163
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
                                 Format          =   "0,00"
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
                              DataField       =   "Gelado"
                              Caption         =   "2o.Preço"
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
                                 ColumnWidth     =   404,787
                              EndProperty
                              BeginProperty Column01 
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1995,024
                              EndProperty
                              BeginProperty Column02 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1124,787
                              EndProperty
                              BeginProperty Column03 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column04 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
                              EndProperty
                           EndProperty
                        End
                     End
                     Begin VB.Frame FraPraticadoDados 
                        Caption         =   "                                                                                           FraPraticadoDados"
                        Height          =   500
                        Left            =   200
                        TabIndex        =   164
                        Top             =   1500
                        Width           =   13300
                        Begin VB.TextBox TxtGridPraticado 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   3
                           Left            =   1215
                           TabIndex        =   168
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridPraticado 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   2
                           Left            =   930
                           Locked          =   -1  'True
                           TabIndex        =   167
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridPraticado 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           Locked          =   -1  'True
                           TabIndex        =   166
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridPraticado 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   360
                           TabIndex        =   165
                           Top             =   0
                           Width           =   280
                        End
                     End
                  End
                  Begin VB.CommandButton CmdPraticadoFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":135CB
                     Style           =   1  'Graphical
                     TabIndex        =   169
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdPraticadoPrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":13E95
                     Style           =   1  'Graphical
                     TabIndex        =   170
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdPraticadoNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":1475F
                     Style           =   1  'Graphical
                     TabIndex        =   171
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdPraticadoLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":15029
                     Style           =   1  'Graphical
                     TabIndex        =   172
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
               End
            End
            Begin VB.Label LblPromocao 
               AutoSize        =   -1  'True
               Caption         =   "&Promoção/Atacado :"
               Height          =   210
               Left            =   240
               TabIndex        =   294
               Top             =   3390
               Width           =   1470
            End
            Begin VB.Label Label8 
               AutoSize        =   -1  'True
               Caption         =   "&Coeficiente 2o.Preço :"
               Height          =   210
               Left            =   6990
               TabIndex        =   296
               Top             =   3330
               Width           =   1590
            End
         End
         Begin Threed.SSFrame FraTabHistorico 
            Height          =   3795
            Left            =   -74800
            TabIndex        =   247
            Top             =   400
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
            Begin VB.ListBox ListaHistorico 
               Columns         =   6
               Height          =   540
               Left            =   120
               Style           =   1  'Checkbox
               TabIndex        =   273
               Top             =   3180
               Width           =   10335
            End
            Begin VB.Frame FraHistoricoPrincipal 
               Caption         =   "FraHistoricoPrincipal"
               Height          =   3105
               Left            =   100
               TabIndex        =   248
               Top             =   120
               Width           =   10500
               Begin VB.Frame FraHistorico 
                  Caption         =   "FraHistorico"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   249
                  Top             =   120
                  Width           =   10300
                  Begin VB.Frame FraHistoricoBase 
                     Caption         =   "FraHistoricoBase"
                     Height          =   2100
                     Left            =   500
                     TabIndex        =   253
                     Top             =   120
                     Width           =   9600
                     Begin VB.Frame FraHistoricoNavega 
                        Caption         =   "FraHistoricoNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   272
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridHistorico 
                           Height          =   1420
                           Left            =   -100
                           TabIndex        =   254
                           Top             =   250
                           Width           =   30000
                           _ExtentX        =   52917
                           _ExtentY        =   2514
                           _Version        =   393216
                           AllowUpdate     =   0   'False
                           BackColor       =   -2147483624
                           BorderStyle     =   0
                           ForeColor       =   0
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
                           ColumnCount     =   28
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
                              DataField       =   "ReposicaoCx"
                              Caption         =   "Repos Cx"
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
                              DataField       =   "ReposicaoUn"
                              Caption         =   "Repos Un"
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
                           BeginProperty Column06 
                              DataField       =   "ReducaocustoBase"
                              Caption         =   "% Red"
                              BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                                 Type            =   1
                                 Format          =   "0,0"
                                 HaveTrueFalseNull=   0
                                 FirstDayOfWeek  =   0
                                 FirstWeekOfYear =   0
                                 LCID            =   1046
                                 SubFormatType   =   1
                              EndProperty
                           EndProperty
                           BeginProperty Column07 
                              DataField       =   "FreteTipo"
                              Caption         =   "FT"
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
                              DataField       =   "Frete"
                              Caption         =   "Frete"
                              BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                                 Type            =   1
                                 Format          =   "0,0"
                                 HaveTrueFalseNull=   0
                                 FirstDayOfWeek  =   0
                                 FirstWeekOfYear =   0
                                 LCID            =   1046
                                 SubFormatType   =   1
                              EndProperty
                           EndProperty
                           BeginProperty Column09 
                              DataField       =   "FreteValor"
                              Caption         =   "Frete Valor"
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
                           BeginProperty Column10 
                              DataField       =   "Ipi"
                              Caption         =   "Ipi"
                              BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                                 Type            =   1
                                 Format          =   "0,0"
                                 HaveTrueFalseNull=   0
                                 FirstDayOfWeek  =   0
                                 FirstWeekOfYear =   0
                                 LCID            =   1046
                                 SubFormatType   =   1
                              EndProperty
                           EndProperty
                           BeginProperty Column11 
                              DataField       =   "IpiValor"
                              Caption         =   "Ipi Valor"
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
                           BeginProperty Column12 
                              DataField       =   "Icms"
                              Caption         =   "Icms"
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
                              DataField       =   "IcmsValor"
                              Caption         =   "Icms Valor"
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
                           BeginProperty Column14 
                              DataField       =   "Desconto"
                              Caption         =   "Desc Fin "
                              BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                                 Type            =   1
                                 Format          =   "0,0"
                                 HaveTrueFalseNull=   0
                                 FirstDayOfWeek  =   0
                                 FirstWeekOfYear =   0
                                 LCID            =   1046
                                 SubFormatType   =   1
                              EndProperty
                           EndProperty
                           BeginProperty Column15 
                              DataField       =   "DescontoValor"
                              Caption         =   "Desc Fin Valor"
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
                              DataField       =   "DescontoNf"
                              Caption         =   "%NF"
                              BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                                 Type            =   1
                                 Format          =   "0,0"
                                 HaveTrueFalseNull=   0
                                 FirstDayOfWeek  =   0
                                 FirstWeekOfYear =   0
                                 LCID            =   1046
                                 SubFormatType   =   1
                              EndProperty
                           EndProperty
                           BeginProperty Column17 
                              DataField       =   "DescontoMercadoria"
                              Caption         =   "%Merc"
                              BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                                 Type            =   1
                                 Format          =   "0,0"
                                 HaveTrueFalseNull=   0
                                 FirstDayOfWeek  =   0
                                 FirstWeekOfYear =   0
                                 LCID            =   1046
                                 SubFormatType   =   1
                              EndProperty
                           EndProperty
                           BeginProperty Column18 
                              DataField       =   "CustoFinal"
                              Caption         =   "Custo Final"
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
                           BeginProperty Column19 
                              DataField       =   "CustoComIcms"
                              Caption         =   "Custo Icms"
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
                           BeginProperty Column20 
                              DataField       =   "CustoPrazo"
                              Caption         =   "Custo Prazo"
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
                           BeginProperty Column21 
                              DataField       =   "CustoVista"
                              Caption         =   "Custo Vista"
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
                           BeginProperty Column22 
                              DataField       =   "CustoDevolucao"
                              Caption         =   "Custo Devol"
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
                           BeginProperty Column23 
                              DataField       =   "CustoTransferencia"
                              Caption         =   "Custo Transf"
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
                           BeginProperty Column24 
                              DataField       =   "Margem"
                              Caption         =   "Margem"
                              BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                                 Type            =   1
                                 Format          =   "0,0"
                                 HaveTrueFalseNull=   0
                                 FirstDayOfWeek  =   0
                                 FirstWeekOfYear =   0
                                 LCID            =   1046
                                 SubFormatType   =   1
                              EndProperty
                           EndProperty
                           BeginProperty Column25 
                              DataField       =   "Venda"
                              Caption         =   "Venda"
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
                           BeginProperty Column26 
                              DataField       =   "Usuario"
                              Caption         =   "Usuario"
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
                           BeginProperty Column27 
                              DataField       =   "Ocorrencia"
                              Caption         =   "Ocorrencia"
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
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   404,787
                              EndProperty
                              BeginProperty Column01 
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   1995,024
                              EndProperty
                              BeginProperty Column02 
                                 Alignment       =   2
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column03 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   1094,74
                              EndProperty
                              BeginProperty Column04 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column05 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column06 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   599,811
                              EndProperty
                              BeginProperty Column07 
                                 Alignment       =   2
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   299,906
                              EndProperty
                              BeginProperty Column08 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   494,929
                              EndProperty
                              BeginProperty Column09 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column10 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   494,929
                              EndProperty
                              BeginProperty Column11 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column12 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   494,929
                              EndProperty
                              BeginProperty Column13 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column14 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   494,929
                              EndProperty
                              BeginProperty Column15 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column16 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   494,929
                              EndProperty
                              BeginProperty Column17 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   494,929
                              EndProperty
                              BeginProperty Column18 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column19 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column20 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column21 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column22 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column23 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column24 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   645,165
                              EndProperty
                              BeginProperty Column25 
                                 Alignment       =   1
                                 ColumnAllowSizing=   -1  'True
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column26 
                                 ColumnWidth     =   2715,024
                              EndProperty
                              BeginProperty Column27 
                                 ColumnWidth     =   3495,118
                              EndProperty
                           EndProperty
                        End
                     End
                     Begin VB.Frame FraHistoricoDados 
                        Caption         =   "                                                                                           FraHistoricoDados"
                        Height          =   500
                        Left            =   200
                        TabIndex        =   255
                        Top             =   1500
                        Width           =   13300
                        Begin VB.OptionButton OptHistorico 
                           Caption         =   "Data"
                           Height          =   255
                           Index           =   1
                           Left            =   1530
                           TabIndex        =   257
                           Top             =   180
                           Width           =   1005
                        End
                        Begin VB.OptionButton OptHistorico 
                           Caption         =   "Empresa"
                           Height          =   255
                           Index           =   0
                           Left            =   210
                           TabIndex        =   256
                           Top             =   180
                           Value           =   -1  'True
                           Width           =   1005
                        End
                        Begin VB.TextBox TxtGridHistorico 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   3000
                           TabIndex        =   258
                           Top             =   150
                           Width           =   1200
                        End
                     End
                  End
                  Begin VB.HScrollBar ScrollHistorico 
                     Height          =   255
                     LargeChange     =   1100
                     Left            =   2130
                     Max             =   6010
                     Min             =   60
                     SmallChange     =   600
                     TabIndex        =   252
                     Top             =   2340
                     Value           =   100
                     Width           =   7995
                  End
                  Begin VB.Frame FraHistoricoBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   250
                     Top             =   2300
                     Width           =   950
                     Begin Threed.SSCommand CmdHistorico 
                        Height          =   300
                        Index           =   0
                        Left            =   0
                        TabIndex        =   251
                        ToolTipText     =   "Filtrar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmCadProdutoEmpresa.frx":158F3
                     End
                  End
                  Begin VB.CommandButton CmdHistoricoFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":15E8D
                     Style           =   1  'Graphical
                     TabIndex        =   259
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdHistoricoPrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":16757
                     Style           =   1  'Graphical
                     TabIndex        =   260
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdHistoricoNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":17021
                     Style           =   1  'Graphical
                     TabIndex        =   261
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdHistoricoLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCadProdutoEmpresa.frx":178EB
                     Style           =   1  'Graphical
                     TabIndex        =   262
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
               End
            End
         End
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   150
         TabIndex        =   32
         Top             =   5130
         Width           =   11115
         _Version        =   65536
         _ExtentX        =   19288
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10770
         Top             =   5520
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
         Left            =   300
         Top             =   5520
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
               Picture         =   "FrmCadProdutoEmpresa.frx":181B5
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoEmpresa.frx":184D1
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoEmpresa.frx":187ED
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoEmpresa.frx":18B09
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoEmpresa.frx":193E5
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoEmpresa.frx":19701
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoEmpresa.frx":19B55
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoEmpresa.frx":19FA9
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoEmpresa.frx":1A2C5
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoEmpresa.frx":1A5DF
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdGrupo 
         Height          =   395
         Index           =   0
         Left            =   200
         TabIndex        =   264
         ToolTipText     =   "GRAVAR e Ir para Anterior do Grupo"
         Top             =   4720
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   697
         _StockProps     =   78
         Picture         =   "FrmCadProdutoEmpresa.frx":1B596
      End
      Begin Threed.SSCommand CmdGrupo 
         Height          =   395
         Index           =   1
         Left            =   700
         TabIndex        =   265
         ToolTipText     =   "GRAVAR e Igualar para todos Sub-Itens Vinculados"
         Top             =   4720
         Width           =   495
         _Version        =   65536
         _ExtentX        =   873
         _ExtentY        =   697
         _StockProps     =   78
         Caption         =   "="
         ForeColor       =   192
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   29.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "FrmCadProdutoEmpresa.frx":1BB30
      End
      Begin Threed.SSCommand CmdGrupo 
         Height          =   395
         Index           =   3
         Left            =   1700
         TabIndex        =   267
         ToolTipText     =   "GRAVAR e Ir para Proximo do Grupo"
         Top             =   4720
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   697
         _StockProps     =   78
         Picture         =   "FrmCadProdutoEmpresa.frx":1BB4C
      End
      Begin Threed.SSCommand CmdGrupo 
         Height          =   395
         Index           =   2
         Left            =   1200
         TabIndex        =   266
         ToolTipText     =   "Listas de Produtos do Grupo SEM GRAVAR"
         Top             =   4720
         Width           =   495
         _Version        =   65536
         _ExtentX        =   873
         _ExtentY        =   697
         _StockProps     =   78
         ForeColor       =   192
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   29.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "FrmCadProdutoEmpresa.frx":1C0E6
      End
      Begin VB.CommandButton CmdFechar 
         Caption         =   "&Fechar"
         Height          =   465
         Left            =   180
         Picture         =   "FrmCadProdutoEmpresa.frx":1C240
         Style           =   1  'Graphical
         TabIndex        =   289
         Top             =   4590
         Width           =   10965
      End
      Begin VB.Image Image1 
         Height          =   240
         Index           =   10
         Left            =   1920
         Picture         =   "FrmCadProdutoEmpresa.frx":1C7CA
         Top             =   5640
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Image Image1 
         Height          =   240
         Index           =   13
         Left            =   2400
         Picture         =   "FrmCadProdutoEmpresa.frx":1CD54
         Top             =   5640
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Image Image1 
         Height          =   240
         Index           =   12
         Left            =   2160
         Picture         =   "FrmCadProdutoEmpresa.frx":1D2DE
         Top             =   5640
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Image Image1 
         Height          =   240
         Index           =   2
         Left            =   1260
         Picture         =   "FrmCadProdutoEmpresa.frx":1D428
         Top             =   5640
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Image Image1 
         Height          =   240
         Index           =   3
         Left            =   1500
         Picture         =   "FrmCadProdutoEmpresa.frx":1D572
         Top             =   5640
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Image Image1 
         Height          =   240
         Index           =   0
         Left            =   1020
         Picture         =   "FrmCadProdutoEmpresa.frx":1DAFC
         Top             =   5640
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label LblNavegacao 
         Alignment       =   2  'Center
         BackColor       =   &H8000000E&
         Caption         =   "CODIGO-DESCRICAO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000009&
         Height          =   195
         Left            =   195
         TabIndex        =   263
         Top             =   4500
         Width           =   9720
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   288
      Left            =   0
      TabIndex        =   80
      Top             =   0
      Width           =   11472
      _ExtentX        =   20241
      _ExtentY        =   503
      ButtonWidth     =   609
      ButtonHeight    =   582
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImlOpcoes"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   10
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdAlterar"
            Object.ToolTipText     =   "Alterar"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdVerificar"
            Object.ToolTipText     =   "Verificar"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdGrid"
            Object.ToolTipText     =   "Grid"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdListar"
            Object.ToolTipText     =   "Listar"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdExportar"
            Object.ToolTipText     =   "Exportar para o Varejo"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdArredonda"
            Object.ToolTipText     =   "Tabela de Arredondamento"
            ImageIndex      =   10
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmCadProdutoEmpresa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim AlterouGelado As Boolean
Dim AlterouMargem As Boolean
Dim Codigo As String
Dim DataInferiorOk As Boolean
Dim Dba As Boolean
Dim IgualarMargem As Boolean
Dim Lista As String
Dim Opcao As String
Dim PrecoPraticado As String
Dim TabelaCriada As String
Dim TblCadProdutoEmpresa As Recordset
Dim TblCadProdutoEmpresaAux As Recordset
Dim UltimoTabNavegacao As Integer
'*********************************************************************************************************************************
'************************************************** CUSTO PRATICADO **************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridCadProdutoCusto As Recordset
Attribute TblGridCadProdutoCusto.VB_VarHelpID = -1
Dim WithEvents TblGridCadProdutoPraticado As Recordset
Attribute TblGridCadProdutoPraticado.VB_VarHelpID = -1
'*********************************************************************************************************************************
'************************************************** PROMOÇÃO *********************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridCadProdutoPromocao As Recordset
Attribute TblGridCadProdutoPromocao.VB_VarHelpID = -1
'*********************************************************************************************************************************
'************************************************** VALIDADE *********************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridCadProdutoValidade As Recordset
Attribute TblGridCadProdutoValidade.VB_VarHelpID = -1
'*********************************************************************************************************************************
'************************************************** MIX **************************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridCadProdutoMix As Recordset
Attribute TblGridCadProdutoMix.VB_VarHelpID = -1
'*********************************************************************************************************************************
'************************************************** ARMAZENAGEM ******************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridCadProdutoArmazenagem As Recordset
Attribute TblGridCadProdutoArmazenagem.VB_VarHelpID = -1
'*********************************************************************************************************************************
'************************************************** CAMPANHA *********************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridCadProdutoCampanha As Recordset
Attribute TblGridCadProdutoCampanha.VB_VarHelpID = -1
'*********************************************************************************************************************************
'************************************************** DEMANDA **********************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridCadProdutoDemanda As Recordset
Attribute TblGridCadProdutoDemanda.VB_VarHelpID = -1
'*********************************************************************************************************************************
'************************************************** HISTORICO ********************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridCadProdutoHistorico As Recordset
Attribute TblGridCadProdutoHistorico.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Screen.MousePointer = vbHourglass
    DoEvents
    TabNavegacao.Enabled = False
    DoEvents
    Unload FrmCadProduto
    Unload FrmCadProdutoDemonstrativo
    '****************************************************************************************************************************
    SQL = " SELECT Nome FROM MnuUsuario WHERE Usuario = " + MSqlStr(UsuarioOracle)
    Set TblUsu = AbreTabela.SqlSELECT(SQL)
    Nome = TblUsu("Nome")
    Set TblUsu = Nothing
    Dba = False
    If InStr(Nome, "(DBA)") <> 0 Then Dba = True
    If InStr(Nome, "(COM)") <> 0 Then Dba = True
    '****************************************************************************************************************************
    ProdutoFormacao
    '****************************************************************************************************************************
    '********************************************* CUSTO PRATICADO **************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "CadProdutoCustoTmp"
    IndiceTmp = "Empresa"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    Set TblGridCadProdutoCusto = New Recordset
    Set TblGridCadProdutoPraticado = New Recordset
    '****************************************************************************************************************************
    '********************************************* PROMOÇÃO *********************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "CadProdutoPromocaoTmp"
    IndiceTmp = "Empresa"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    Set TblGridCadProdutoPromocao = New Recordset
    '****************************************************************************************************************************
    '********************************************* VALIDADE *********************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "CadProdutoValidadeTmp"
    IndiceTmp = "Empresa"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    Set TblGridCadProdutoValidade = New Recordset
    '****************************************************************************************************************************
    '********************************************* MIX **************************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "CadProdutoMixTmp"
    IndiceTmp = "Empresa"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    Set TblGridCadProdutoMix = New Recordset
    '****************************************************************************************************************************
    '********************************************* ARMAZENAGEM ******************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "CadProdutoArmazenagemTmp"
    IndiceTmp = "Empresa"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    Set TblGridCadProdutoArmazenagem = New Recordset
    '****************************************************************************************************************************
    '********************************************* CAMPANHA *********************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "CadProdutoCampanhaTmp"
    IndiceTmp = "Empresa"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    Set TblGridCadProdutoCampanha = New Recordset
    '****************************************************************************************************************************
    '********************************************* DEMANDA **********************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "CadProdutoDemandaTmp"
    IndiceTmp = "Empresa"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    Set TblGridCadProdutoDemanda = New Recordset
    '****************************************************************************************************************************
    '********************************************* HISTORICO ********************************************************************
    '****************************************************************************************************************************
    Set TblGridCadProdutoHistorico = New Recordset
    ListaHistorico.Clear
    ListaHistorico.AddItem ("Empresa")                 '0
    ListaHistorico.AddItem ("Fantasia")                '1
    ListaHistorico.AddItem ("Data")                    '2
    ListaHistorico.AddItem ("Praticado")               '3
    ListaHistorico.AddItem ("ReposicaoCx")             '4
    ListaHistorico.AddItem ("ReposicaoUn")             '5
    ListaHistorico.AddItem ("ReducaoCustoBase")        '6
    ListaHistorico.AddItem ("FreteTipo")               '7
    ListaHistorico.AddItem ("Frete")                   '8
    ListaHistorico.AddItem ("FreteValor")              '9
    ListaHistorico.AddItem ("Ipi")                     '10
    ListaHistorico.AddItem ("IpiValor")                '11
    ListaHistorico.AddItem ("Icms")                    '12
    ListaHistorico.AddItem ("IcmsValor")               '13
    ListaHistorico.AddItem ("Desconto")                '14
    ListaHistorico.AddItem ("DescontoValor")           '15
    ListaHistorico.AddItem ("DescontoNf")              '16
    ListaHistorico.AddItem ("DescontoMercadoria")      '17
    ListaHistorico.AddItem ("CustoFinal")              '18
    ListaHistorico.AddItem ("CustoIcms")               '19
    ListaHistorico.AddItem ("CustoPrazo")              '20
    ListaHistorico.AddItem ("CustoVista")              '21
    ListaHistorico.AddItem ("CustoDevolucao")          '22
    ListaHistorico.AddItem ("CustoTransferencia")      '23
    ListaHistorico.AddItem ("Margem")                  '24
    ListaHistorico.AddItem ("Venda")                   '25
    ListaHistorico.AddItem ("Usuario")                 '26
    ListaHistorico.AddItem ("Ocorrencia")              '27
    ListaHistorico.Selected(0) = True  ' Empresa
    ListaHistorico.Selected(1) = True  ' Fantasia
    ListaHistorico.Selected(2) = True  ' Data
    ListaHistorico.Selected(3) = True  ' Praticado
    ListaHistorico.Selected(4) = True  ' ReposicaoCx
    ListaHistorico.Selected(5) = True  ' ReposicaoUn
    ListaHistorico.Selected(27) = True ' Ocorrencia
    ListaHistorico.ListIndex = 0
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    PosicionarGrid
    Ativa_Botao
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    If CDate(TblWorkEmp("Data")) > CDate(Date) Then
        MsgBox UCase("Para Ajustes de Custos e Preços Não é Permitido" + Chr(13) + Chr(13) + "             Data Superior a " + Format(Date, "DD/MM/YYYY")), vbCritical, "Atenção"
        FrmMnuWorkEmp.Show
        Unload Me
    End If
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
    ListaGrupo.Clear
    CmdGrupo(0).Visible = False
    CmdGrupo(1).Visible = False
    CmdGrupo(2).Visible = False
    CmdGrupo(3).Visible = False
    ListaGrupo.Visible = False
    TabNavegacao.Enabled = False
    Opcao = ""
    MensStatusBar ""
    Gravar.Caption = ""
    Gravar.Visible = True
    Gravar.Enabled = False
    Gravar.Enabled = False
    Limpa_Campos
    '****************************************************************************************************************************
    Desativa_Campos
    '****************************************************************************************************************************
    '********************************************* BOTOES ***********************************************************************
    '****************************************************************************************************************************
    Formulario = UCase(Mid(Me.Name, 4))
    Dim Botao(20)
    Dim BotaoOk(20)
    Dim BotaoMax
    '****************************************************************************************************************************
    Botao(1) = "Alteração":          BotaoOk(1) = 1
    Botao(2) = "Verificar":          BotaoOk(2) = 2
    Botao(3) = "Consultar":          BotaoOk(3) = 3
    Botao(4) = "Grid de Consulta":   BotaoOk(4) = 4
    Botao(5) = "Listagens":          BotaoOk(5) = 6
    Botao(6) = "Exportação":         BotaoOk(6) = 8
    Botao(7) = "Arredondamento":     BotaoOk(7) = 10
    '****************************************************************************************************************************
    BotaoMax = "07": Formulario = Mid(UCase(Me.Name), 4)
    '****************************************************************************************************************************
    For A = 1 To BotaoMax
        TlbOpcoes.Buttons(A).Enabled = True
    Next A
    '****************************************************************************************************************************
    '********************************************* ADICIONAR BOTOES *************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + AspTip + Formulario + AspTip
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Botao = " + AspTip + BotaoMax + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = " DELETE MnuBotao WHERE Programa= " + AspTip + Formulario + AspTip
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS OS BOTÕES" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO " + Formulario + "." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox UCase(Ms), vbCritical, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + AspTip + Formulario + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        For A = 1 To Val(BotaoMax)
            SQL = " INSERT INTO MnuBotao(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Botao , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + "VALUES (" + Chr(13)
            SQL = SQL + AspTip + Formulario + AspTip + ", " + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + MSqlStr(MascRet) + ", " + Chr(13)
            SQL = SQL + MSqlStr(Botao(A)) + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " BotaoAcesso = " + MSqlStr(Left(String(Val(BotaoMax), "X") + Space(20), 20))
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Programa = " + AspTip + Formulario + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT BotaoAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " Programa = " + AspTip + Formulario + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + MSqlStr(UsuarioOracle) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then Exit Sub
    For A = 1 To Val(BotaoMax)
        TlbOpcoes.Buttons(BotaoOk(A)).Enabled = True
        If Mid(TblCons("BotaoAcesso"), A, 1) <> "X" Then TlbOpcoes.Buttons(BotaoOk(A)).Visible = False
    Next A
    TlbOpcoes.Buttons(A + 1).Enabled = True
    '****************************************************************************************************************************
    Set TblCons = Nothing
    TabNavegacao.Tab = 0
End Sub
Private Sub Desativa_Botao()
    TabNavegacao.Enabled = True
    On Error Resume Next
    For A = 1 To 20
        TlbOpcoes.Buttons(A).Enabled = False
    Next A
    Ativa_Campos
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
    Pasta(2) = "Validade":            PastaOk(2) = True
    Pasta(3) = "Mix":                 PastaOk(3) = True
    Pasta(4) = "Promoção":            PastaOk(4) = True
    Pasta(5) = "Custo":               PastaOk(5) = True
    Pasta(6) = "Praticado":           PastaOk(6) = True
    Pasta(7) = "Armazenagem":         PastaOk(7) = True
    Pasta(8) = "Demanda":             PastaOk(8) = True
    Pasta(9) = "Campanha":            PastaOk(9) = True
    Pasta(10) = "Histórico":          PastaOk(10) = True
    '****************************************************************************************************************************
    PastaMax = "10"
    '****************************************************************************************************************************
    '********************************************* ADICIONAR PASTAS *************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT * FROM MnuPasta WHERE Programa= " + AspTip + UCase("CadProdutoEmpresa") + AspTip
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Pasta = " + MSqlStr(PastaMax)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = " DELETE MnuPasta WHERE Programa= " + AspTip + UCase("CadProdutoEmpresa") + AspTip
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS AS PASTAS" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO " + UCase(CadProdutoEmpresa) + " ." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox UCase(Ms), vbCritical, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM MnuPasta WHERE Programa= " + AspTip + UCase("CadProdutoEmpresa") + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        For A = 1 To Val(PastaMax)
            SQL = " INSERT INTO MnuPasta(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Pasta , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + "VALUES (" + Chr(13)
            SQL = SQL + AspTip + UCase("CadProdutoEmpresa") + AspTip + ", " + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + MSqlStr(MascRet) + ", " + Chr(13)
            SQL = SQL + MSqlStr(Pasta(A)) + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " PastaAcesso = " + MSqlStr(Left(String(Val(PastaMax), "X") + Space(20), 20))
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Programa = " + AspTip + UCase("CadProdutoEmpresa") + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT PastaAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " Programa = " + AspTip + UCase("CadProdutoEmpresa") + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + MSqlStr(UsuarioOracle) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    For A = 1 To Val(PastaMax)
        If Mid(TblCons("PastaAcesso"), A, 1) <> "X" Then PastaOk(A) = False
    Next A
    '****************************************************************************************************************************
    TxtCodigo.Enabled = True
    If PastaOk(1) = True Then
        '************************************************************************************************************************
        '***************************************** CADASTRO *********************************************************************
        '************************************************************************************************************************
        'TxtCadastro.Enabled = True
        'TxtAtivo.Enabled = True
        'TxtClasse.Enabled = True
        'TxtGrupo.Enabled = True
        'TxtEspecificacao.Enabled = True
        'TxtNome.Enabled = True
        'TxtReferencia.Enabled = True
        'TxtNomeReduzido.Enabled = True
        'TxtCapacidade.Enabled = True
        'TxtTabelado.Enabled = True
        'TxtUnidade.Enabled = True
        'TxtEan.Enabled = True
        'TxtEan13.Enabled = True
        'TxtDum14.Enabled = True
        'TxtVinculo.Enabled = True
        'TxtNomeComplementar.Enabled = True
        'TxtCompraFator.Enabled = True
        'TxtConversorFator.Enabled = True
        'TxtConversorUnidade.Enabled = True
        'TxtCreditoPisPer.Enabled = True
        'TxtCreditoCofinsPer.Enabled = True
    End If
    If PastaOk(2) = True Then
        '************************************************************************************************************************
        '***************************************** VALIDADE *********************************************************************
        '************************************************************************************************************************
        FraTabValidade.Enabled = True
    End If
    If PastaOk(3) = True Then
        '************************************************************************************************************************
        '***************************************** MIX **************************************************************************
        '************************************************************************************************************************
        FraTabMix.Enabled = True
    End If
    If PastaOk(4) = True Then
        '************************************************************************************************************************
        '***************************************** PROMOCAO *********************************************************************
        '************************************************************************************************************************
        FraTabPromocao.Enabled = True
    End If
    If PastaOk(5) = True Then
        '************************************************************************************************************************
        '***************************************** CUSTO ************************************************************************
        '************************************************************************************************************************
        FraTabCusto.Enabled = True
    End If
    If PastaOk(6) = True Then
        '************************************************************************************************************************
        '***************************************** PRATICADO ********************************************************************
        '************************************************************************************************************************
        FraTabPraticado.Enabled = True
    End If
    If PastaOk(7) = True Then
        '************************************************************************************************************************
        '***************************************** ARMAZENAGEM ******************************************************************
        '************************************************************************************************************************
        FraTabArmazenagem.Enabled = True
    End If
    If PastaOk(8) = True Then
        '************************************************************************************************************************
        '***************************************** DEMANDA **********************************************************************
        '************************************************************************************************************************
        FraTabDemanda.Enabled = True
    End If
    If PastaOk(9) = True Then
        '************************************************************************************************************************
        '***************************************** CAMPANHA *********************************************************************
        '************************************************************************************************************************
        FraTabCampanha.Enabled = True
    End If
    If PastaOk(10) = True Then
        '************************************************************************************************************************
        '***************************************** HISTORICO ********************************************************************
        '************************************************************************************************************************
        FraTabHistorico.Enabled = True
    End If
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    '****************************************************************************************************************************
    '********************************************* CADASTRO *********************************************************************
    '****************************************************************************************************************************
    TxtCadastro.Enabled = False
    TxtAtivo.Enabled = False
    TxtClasse.Enabled = False
    TxtGrupo.Enabled = False
    TxtEspecificacao.Enabled = False
    TxtNome.Enabled = False
    TxtReferencia.Enabled = False
    TxtNomeReduzido.Enabled = False
    TxtCapacidade.Enabled = False
    TxtTabelado.Enabled = False
    TxtUnidade.Enabled = False
    TxtEan.Enabled = False
    TxtEan13.Enabled = False
    TxtDum14.Enabled = False
    TxtVinculo.Enabled = False
    TxtNomeComplementar.Enabled = False
    TxtCompraFator.Enabled = False
    TxtConversorFator.Enabled = False
    TxtConversorUnidade.Enabled = False
    TxtCreditoPisPer.Enabled = False
    TxtCreditoCofinsPer.Enabled = False
    '****************************************************************************************************************************
    '********************************************* VALIDADE *********************************************************************
    '****************************************************************************************************************************
    FraTabValidade.Enabled = False
    '****************************************************************************************************************************
    '********************************************* MIX **************************************************************************
    '****************************************************************************************************************************
    FraTabMix.Enabled = False
    '****************************************************************************************************************************
    '********************************************* PROMOCAO *********************************************************************
    '****************************************************************************************************************************
    FraTabPromocao.Enabled = False
    '****************************************************************************************************************************
    '********************************************* CUSTO ************************************************************************
    '****************************************************************************************************************************
    FraTabCusto.Enabled = False
    '****************************************************************************************************************************
    '********************************************* PRATICADO ********************************************************************
    '****************************************************************************************************************************
    FraTabPraticado.Enabled = False
    '****************************************************************************************************************************
    '********************************************* ARMAZENAGEM ******************************************************************
    '****************************************************************************************************************************
    FraTabArmazenagem.Enabled = False
    '****************************************************************************************************************************
    '********************************************* DEMANDA **********************************************************************
    '****************************************************************************************************************************
    FraTabDemanda.Enabled = False
    '****************************************************************************************************************************
    '********************************************* CAMPANHA *********************************************************************
    '****************************************************************************************************************************
    FraTabCampanha.Enabled = False
    '****************************************************************************************************************************
    '********************************************* HISTORICO ********************************************************************
    '****************************************************************************************************************************
    FraTabHistorico.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub Limpa_Campos()
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    CmdFechar.Visible = False
    CmdOkEfetivar.Enabled = False
    '****************************************************************************************************************************
    AlterouGelado = False
    AlterouMargem = False
    FocoPoint = False
    LblClasseDescricao = ""
    LblEspecieDescricao = ""
    LblEspecificacaoDescricao = ""
    LblGrupoDescricao = ""
    LblIcms = ""
    LblNavegacao = ""
    LblUnConversor = ""
    LblVinculoDescricao = ""
    ListaGrupo.Clear
    TxtAtivo = ""
    TxtCapacidade = ""
    TxtClasse = ""
    TxtCodigo = ""
    TxtCodigo.BackColor = &H80000005
    TxtCoefPreco = ""
    TxtCompraFator = ""
    TxtConversorFator = ""
    TxtConversorUnidade = ""
    TxtDum14 = ""
    TxtEan = ""
    TxtEan13 = ""
    TxtEspecie = ""
    TxtEspecificacao = ""
    TxtGrupo = ""
    TxtNome = ""
    TxtNomeComplementar = ""
    TxtNomeReduzido = ""
    TxtPromocao = ""
    TxtReferencia = ""
    TxtTabelado.Enabled = False
    TxtUnidade = ""
    TxtVinculo = ""
    '****************************************************************************************************************************
    '********************************************* CUSTO PRATICADO **************************************************************
    '****************************************************************************************************************************
    ScrollCusto = 0
    For A = 0 To 26
        TxtGridCusto(A) = ""
    Next A
    '****************************************************************************************************************************
    ScrollPraticado = 0
    For A = 0 To 3
        TxtGridPraticado(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = " DELETE CadProdutoCustoTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoCusto.Close
    On Error GoTo 0
    SQL = " SELECT 1 FROM DUAL"
    TblGridCadProdutoCusto.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridCusto.DataSource = TblGridCadProdutoCusto
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoPraticado.Close
    On Error GoTo 0
    SQL = " SELECT 1 FROM DUAL"
    TblGridCadProdutoPraticado.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridPraticado.DataSource = TblGridCadProdutoPraticado
    '****************************************************************************************************************************
    '********************************************* PROMOÇÃO *********************************************************************
    '****************************************************************************************************************************
    ScrollPromocao = 0
    For A = 0 To 6
        TxtGridPromocao(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = " DELETE CadProdutoPromocaoTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoPromocao.Close
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = " SELECT 1 FROM DUAL"
    TblGridCadProdutoPromocao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridPromocao.DataSource = TblGridCadProdutoPromocao
    '****************************************************************************************************************************
    '********************************************* VALIDADE *********************************************************************
    '****************************************************************************************************************************
    ScrollValidade = 0
    For A = 0 To 2
        TxtGridValidade(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = " DELETE CadProdutoValidadeTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoValidade.Close
    On Error GoTo 0
    SQL = " SELECT 1 FROM DUAL"
    TblGridCadProdutoValidade.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridValidade.DataSource = TblGridCadProdutoValidade
    '****************************************************************************************************************************
    '********************************************* MIX **************************************************************************
    '****************************************************************************************************************************
    ScrollMix = 0
    For A = 0 To 2
        TxtGridMix(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = " DELETE CadProdutoMixTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoMix.Close
    On Error GoTo 0
    SQL = " SELECT 1 FROM DUAL"
    TblGridCadProdutoMix.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridMix.DataSource = TblGridCadProdutoMix
    '****************************************************************************************************************************
    '********************************************* ARMAZENAGEM ******************************************************************
    '****************************************************************************************************************************
    ScrollArmazenagem = 0
    For A = 0 To 3
        TxtGridArmazenagem(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = " DELETE CadProdutoArmazenagemTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoArmazenagem.Close
    On Error GoTo 0
    SQL = " SELECT 1 FROM DUAL"
    TblGridCadProdutoArmazenagem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridArmazenagem.DataSource = TblGridCadProdutoArmazenagem
    '****************************************************************************************************************************
    '********************************************* CAMPANHA *********************************************************************
    '****************************************************************************************************************************
    ScrollCampanha = 0
    For A = 0 To 4
        TxtGridCampanha(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = " DELETE CadProdutoCampanhaTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoCampanha.Close
    On Error GoTo 0
    SQL = " SELECT 1 FROM DUAL"
    TblGridCadProdutoCampanha.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridCampanha.DataSource = TblGridCadProdutoCampanha
    '****************************************************************************************************************************
    '********************************************* DEMANDA **********************************************************************
    '****************************************************************************************************************************
    LblMinMaxCalc = ""
    ScrollDemanda = 0
    For A = 0 To 19
        TxtGridDemanda(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = " DELETE CadProdutoDemandaTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoDemanda.Close
    On Error GoTo 0
    SQL = " SELECT 1 FROM DUAL"
    TblGridCadProdutoDemanda.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridDemanda.DataSource = TblGridCadProdutoDemanda
    '****************************************************************************************************************************
    '********************************************* HISTORICO ********************************************************************
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoHistorico.Close
    On Error GoTo 0
    SQL = " SELECT 1 FROM DUAL"
    TblGridCadProdutoHistorico.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridHistorico.DataSource = TblGridCadProdutoHistorico
    ScrollHistorico = 0
    For A = 0 To 0
        TxtGridHistorico(A) = ""
    Next A
    '****************************************************************************************************************************
    TxtGridHistorico(0) = TblWorkEmp("Empresa")
End Sub
'*********************************************************************************************************************************
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    Gravar.Visible = True
    If TxtCodigo <> "" Then CmdOkEfetivar.Enabled = True
    Gravar.Visible = True
    CmdOkEfetivar.Enabled = True
    CmdOkEfetivar.Visible = True
    If TabNavegacao.Tab = 3 Then
        ListaPromocaoAtiva.Clear
        Gravar.Visible = False
        CmdOkEfetivar.Enabled = False
    End If
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 7 Then
        If InStr(LblMinMaxCalc, "NÃO") <> 0 Then
           TxtGridDemanda(5).Locked = False
           TxtGridDemanda(6).Locked = False
        Else
           TxtGridDemanda(5).Locked = True
           TxtGridDemanda(6).Locked = False
        End If
    End If
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 9 Then
        For A = 0 To 27
            DBGridHistorico.Columns(A).Visible = False
        Next A
        For A = 0 To 27
            If ListaHistorico.Selected(A) = True Then
                DBGridHistorico.Columns(A).Visible = True
            End If
        Next A
    End If
    '****************************************************************************************************************************
    On Error Resume Next
    If TabNavegacao.Tab <> 0 Then
        If TxtCodigo = "" Then
            TabNavegacao.Tab = 0
            MsgBox "Selecione um Código ", vbExclamation, "Atenção"
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
    CmdGravarVinculo.Visible = False
    If TabNavegacao.Tab = 1 Then UltimoTabNavegacao = TabNavegacao.Tab: TxtGridValidade(0).SetFocus
    If TabNavegacao.Tab = 2 Then UltimoTabNavegacao = TabNavegacao.Tab: TxtGridMix(0).SetFocus
    If TabNavegacao.Tab = 3 Then UltimoTabNavegacao = TabNavegacao.Tab: TxtGridPromocao(0).SetFocus
    If TabNavegacao.Tab = 4 Then UltimoTabNavegacao = TabNavegacao.Tab: TxtGridCusto(0).SetFocus
    If TabNavegacao.Tab = 5 Then UltimoTabNavegacao = TabNavegacao.Tab: TxtGridPraticado(0).SetFocus
    If TabNavegacao.Tab = 6 Then UltimoTabNavegacao = TabNavegacao.Tab: TxtGridArmazenagem(0).SetFocus
    If TabNavegacao.Tab = 7 Then UltimoTabNavegacao = TabNavegacao.Tab: TxtGridDemanda(0).SetFocus
    If TabNavegacao.Tab = 8 Then UltimoTabNavegacao = TabNavegacao.Tab: TxtGridCampanha(0).SetFocus
    If TabNavegacao.Tab = 10 Then
        CmdOkEfetivar.Visible = False
        CmdGravarVinculo.Visible = True
        Prod = TxtCodigo
        If Prod = "" Then Exit Sub
        '************************************************************************************************************************
        SQL = " SELECT Vinculo FROM CadProduto WHERE Codigo  = " + MSqlStr(Prod)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Ativo = " + MSqlStr("X") + Chr(13)
        Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsVinc.EOF) Then
            CodigoVinculado = TblConsVinc("Vinculo")
            If TblConsVinc.EOF Then
                Set TblConsVinc = Nothing
                Exit Sub
            End If
        End If
        Set TblConsVinc = Nothing
        '************************************************************************************************************************
        ListaProdutoVinculado.Clear
        '************************************************************************************************************************
        SQL = " SELECT Codigo,Vinculo,NomeComplementar,Classe,Grupo,Especificacao,Setor,Reposicao FROM CadProduto WHERE (Vinculo = " + MSqlStr(Prod) + " AND Codigo <> Vinculo) OR Vinculo = " + MSqlStr(TxtVinculo)
        Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsVinc.EOF) Then
            TblConsVinc.MoveFirst
            While Not (TblConsVinc.EOF)
                Ms = ""
                Ms = Ms + Left(MNull(TblConsVinc("NomeComplementar")) + Space(50), 50) + " "
                Ms = Ms + TblConsVinc("Codigo") + " "
                Ms = Ms + TblConsVinc("Vinculo") + " "
                Ms = Ms + TblConsVinc("Classe") + " "
                Ms = Ms + TblConsVinc("Grupo") + " "
                Ms = Ms + TblConsVinc("Classe") + " "
                Ms = Ms + TblConsVinc("Especificacao") + " "
                Ms = Ms + TblConsVinc("Setor") + " "
                MascTip = "999#.##": MascCpo = TblConsVinc("Reposicao"): Mascara
                Ms = Ms + MascRet
                ListaProdutoVinculado.AddItem (Ms)
                TblConsVinc.MoveNext
            Wend
        End If
        Set TblConsVinc = Nothing
        '************************************************************************************************************************
        ListaProdutoVinculadoDisp.Clear
        '************************************************************************************************************************
        SQL = " SELECT Codigo,Vinculo,NomeComplementar,Classe,Grupo,Especificacao,Setor,Reposicao FROM CadProduto "
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Ativo = " + MSqlStr("X") + Chr(13)
        If ListaProdutoVinculado.ListCount <> 0 Then
            SQL = SQL + " AND " + Chr(13)
            For A = 0 To ListaProdutoVinculado.ListCount - 1
                If A = 0 Then
                    SQL = SQL + " Codigo NOT IN ("
                End If
                SQL = SQL + AspTip + Mid(ListaProdutoVinculado.List(A), 52, 7) + AspTip
                If A <> ListaProdutoVinculado.ListCount - 1 Then
                    SQL = SQL + ","
                Else
                    SQL = SQL + ")"
                End If
            Next A
        End If
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Grupo = " + AspTip + TxtGrupo + AspTip
        Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsVinc.EOF) Then
            TblConsVinc.MoveFirst
            While Not (TblConsVinc.EOF)
                Ms = ""
                Ms = Ms + Left(MNull(TblConsVinc("NomeComplementar")) + Space(50), 50) + " "
                Ms = Ms + TblConsVinc("Codigo") + " "
                Ms = Ms + TblConsVinc("Vinculo") + " "
                Ms = Ms + TblConsVinc("Classe") + " "
                Ms = Ms + TblConsVinc("Grupo") + " "
                Ms = Ms + TblConsVinc("Classe") + " "
                Ms = Ms + TblConsVinc("Especificacao") + " "
                Ms = Ms + TblConsVinc("Setor") + " "
                MascTip = "999#.##": MascCpo = TblConsVinc("Reposicao"): Mascara
                Ms = Ms + MascRet
                ListaProdutoVinculadoDisp.AddItem (Ms)
                TblConsVinc.MoveNext
            Wend
        End If
        Set TblConsVinc = Nothing
    End If
End Sub
Private Sub ListaProdutoVinculado_DblClick()
    Lista = ListaProdutoVinculado
    If Lista = "" Then Exit Sub
    ListaProdutoVinculadoDisp.AddItem (Lista)
    ListaProdutoVinculado.RemoveItem (ListaProdutoVinculado.ListIndex)
    ListaProdutoVinculado.SetFocus
End Sub
Private Sub ListaProdutoVinculadoDisp_DblClick()
    Lista = ListaProdutoVinculadoDisp
    If Lista = "" Then Exit Sub
    For A = 0 To ListaProdutoVinculado.ListCount - 1
        CodCabeca = Mid(ListaProdutoVinculado.List(A), 52, 7)
        CodVinculo = Mid(ListaProdutoVinculado.List(A), 60, 7)
        If CodCabeca = CodVinculo Then
            CodMestre = CodCabeca
            Exit For
        End If
    Next A
    Lista = Left(Lista, 59) + CodMestre + Mid(Lista, 67)
    ListaProdutoVinculado.AddItem (Lista)
    ListaProdutoVinculadoDisp.RemoveItem (ListaProdutoVinculadoDisp.ListIndex)
    ListaProdutoVinculadoDisp.SetFocus
End Sub
Private Sub CmdGravarVinculo_Click()
    Screen.MousePointer = vbHourglass
    For A = 0 To ListaProdutoVinculado.ListCount - 1
        CodCabeca = Mid(ListaProdutoVinculado.List(A), 52, 7)
        CodVinculo = Mid(ListaProdutoVinculado.List(A), 60, 7)
        If CodCabeca = CodVinculo Then
            CodMestre = CodCabeca
            Exit For
        End If
    Next A
    If CodMestre = "" Then
        CodMestre = TxtCodigo
    End If
    For A = 0 To ListaProdutoVinculado.ListCount - 1
        CodCabeca = Mid(ListaProdutoVinculado.List(A), 52, 7)
        If CodMestre = "" Then CodMestre = CodCabeca
        SQL = " UPDATE CadProduto SET "
        SQL = SQL + " Vinculo = " + MSqlStr(CodMestre)
        SQL = SQL + " WHERE"
        SQL = SQL + " Codigo = " + MSqlStr(CodCabeca)
        AbreTabela.SqlSELECT (SQL)
    Next A
    If ListaProdutoVinculadoDisp.ListCount <> 0 Then
        For A = 0 To ListaProdutoVinculadoDisp.ListCount - 1
            CodCabeca = Mid(ListaProdutoVinculadoDisp.List(A), 52, 7)
            CodVinculo = Mid(ListaProdutoVinculadoDisp.List(A), 60, 7)
            If CodVinculo = CodMestre Then
                SQL = " UPDATE CadProduto SET "
                SQL = SQL + " Vinculo = " + MSqlStr(CodCabeca)
                SQL = SQL + " WHERE"
                SQL = SQL + " Codigo = " + MSqlStr(CodCabeca)
                AbreTabela.SqlSELECT (SQL)
            End If
        Next A
    End If
    Screen.MousePointer = 0
    MsgBox "Gravado com Sucesso !!!", vbExclamation, "Atenção"
End Sub
Private Sub Ler_Tabela()
    Limpa_Campos
    SQL = " SELECT * FROM CadProduto WHERE Codigo = " + MSqlStr(Codigo)
    Set TblCadProdutoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCadProdutoAux("Codigo"))) Then TxtCodigo = TblCadProdutoAux("Codigo") Else TxtCodigo = ""
    If Not (IsNull(TblCadProdutoAux("Ativo"))) Then TxtAtivo = TblCadProdutoAux("Ativo") Else TxtAtivo = ""
    If Not (IsNull(TblCadProdutoAux("Especie"))) Then TxtEspecie = TblCadProdutoAux("Especie") Else TxtEspecie = ""
    If Not (IsNull(TblCadProdutoAux("Classe"))) Then TxtClasse = TblCadProdutoAux("Classe") Else TxtClasse = ""
    If Not (IsNull(TblCadProdutoAux("Grupo"))) Then TxtGrupo = TblCadProdutoAux("Grupo") Else TxtGrupo = ""
    If Not (IsNull(TblCadProdutoAux("Especificacao"))) Then TxtEspecificacao = TblCadProdutoAux("Especificacao") Else TxtEspecificacao = ""
    If Not (IsNull(TblCadProdutoAux("Nome"))) Then TxtNome = TblCadProdutoAux("Nome") Else TxtNome = ""
    If Not (IsNull(TblCadProdutoAux("Referencia"))) Then TxtReferencia = TblCadProdutoAux("Referencia") Else TxtReferencia = ""
    If Not (IsNull(TblCadProdutoAux("NomeReduzido"))) Then TxtNomeReduzido = TblCadProdutoAux("NomeReduzido") Else TxtNomeReduzido = ""
    If Not (IsNull(TblCadProdutoAux("NomeComplementar"))) Then TxtNomeComplementar = TblCadProdutoAux("NomeComplementar") Else TxtNomeComplementar = ""
    If Not (IsNull(TblCadProdutoAux("Capacidade"))) Then TxtCapacidade = TblCadProdutoAux("Capacidade") Else TxtCapacidade = ""
    If Not (IsNull(TblCadProdutoAux("Tabelado"))) Then TxtTabelado = TblCadProdutoAux("Tabelado") Else TxtTabelado = ""
    If Not (IsNull(TblCadProdutoAux("Unidade"))) Then TxtUnidade = TblCadProdutoAux("Unidade") Else TxtUnidade = ""
    If Not (IsNull(TblCadProdutoAux("Ean"))) Then TxtEan = TblCadProdutoAux("Ean") Else TxtEan = "0000000000000"
    If Not (IsNull(TblCadProdutoAux("Ean13"))) Then TxtEan13 = TblCadProdutoAux("Ean13") Else TxtEan13 = "0000000000000"
    If Not (IsNull(TblCadProdutoAux("Dum14"))) Then TxtDum14 = TblCadProdutoAux("Dum14") Else TxtDum14 = "00000000000000"
    If Not (IsNull(TblCadProdutoAux("Vinculo"))) Then TxtVinculo = TblCadProdutoAux("Vinculo") Else TxtVinculo = TxtCodigo
    If Not (IsNull(TblCadProdutoAux("CompraFator"))) Then MascTip = "99999#,######": MascCpo = TblCadProdutoAux("CompraFator"): Mascara: TxtCompraFator = MascRet Else TxtCompraFator = "0,000"
    If Not (IsNull(TblCadProdutoAux("ConversorFator"))) Then MascTip = "99999#,######": MascCpo = TblCadProdutoAux("ConversorFator"): Mascara: TxtConversorFator = MascRet Else TxtConversorFator = "0,000"
    If Not (IsNull(TblCadProdutoAux("ConversorUnidade"))) Then TxtConversorUnidade = TblCadProdutoAux("ConversorUnidade") Else TxtConversorUnidade = TxtUnidade
    If Not (IsNull(TblCadProdutoAux("CreditoPisPer"))) Then MascTip = "999#,##": MascCpo = TblCadProdutoAux("CreditoPisPer"): Mascara: TxtCreditoPisPer = MascRet
    If Not (IsNull(TblCadProdutoAux("CreditoCofinsPer"))) Then MascTip = "999#,##": MascCpo = TblCadProdutoAux("CreditoCofinsPer"): Mascara: TxtCreditoCofinsPer = MascRet
    
    
    If Not (IsNull(TblCadProdutoAux("Promocao"))) Then MascTip = "999#,##": MascCpo = TblCadProdutoAux("Promocao"): Mascara: TxtPromocao = MascRet
    If Not (IsNull(TblCadProdutoAux("CoefPreco"))) Then MascTip = "999#,#####": MascCpo = TblCadProdutoAux("CoefPreco"): Mascara: TxtCoefPreco = MascRet
    
    '****************************************************************************************************************************
    If TblCadProdutoAux("MinMaxCalc") = "X" Then
        LblMinMaxCalc = "Estoques Mínimo e Máximo CALCULADO pelo Sistema"
    Else
        LblMinMaxCalc = "Estoques Mínimo e Máximo NÃO CALCULADO pelo Sistema"
    End If
    '****************************************************************************************************************************
    LogTab = False: If TxtTabelado = "X" Then LogTab = True
    DBGridCusto.Columns(3).Caption = "Repos. " + TxtConversorUnidade
    DBGridCusto.Columns(4).Caption = "Repos. " + TxtUnidade
    LblUnConversor = TxtUnidade
    DescricaoVinculo
    DescricaoClasse
    DescricaoGrupo
    DescricaoEspecificacao
    Set TblCons = Nothing
    LblNavegacao = TxtCodigo + "   " + TxtNome + " [" + CStr(MVal(TxtCompraFator)) + " " + LblUnConversor + " = " + CStr(MVal(TxtConversorFator)) + " " + TxtConversorUnidade + "]"
    Codigo = TxtCodigo
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoCusto WHERE Codigo = " + MSqlStr(Codigo) + " AND Data > SYSDATE + 1"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    GeraCusto
    DisplayCusto
    DisplayPraticado
    '****************************************************************************************************************************
    DisplayPromocao
    '****************************************************************************************************************************
    GeraValidade
    DisplayValidade
    '****************************************************************************************************************************
    GeraMix
    DisplayMix
    '****************************************************************************************************************************
    GeraArmazenagem
    DisplayArmazenagem
    '****************************************************************************************************************************
    GeraCampanha
    DisplayCampanha
    '****************************************************************************************************************************
    GeraDemanda
    DisplayDemanda
    '****************************************************************************************************************************
    CarregaListaGrupo
    '****************************************************************************************************************************
    SQL = " SELECT Aliquota FROM CadProdutoDepartamento WHERE Codigo = " + AspTip + TblCadProdutoAux("Departamento") + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblIcms = MStr(TblCons("Aliquota"))
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    CmdOkEfetivar.Enabled = True
    '****************************************************************************************************************************
    TabNavegacao.Tab = UltimoTabNavegacao
    DataInferiorOk = False
End Sub
Private Sub CarregaListaGrupo()
    CarregaOk = True
    For A = 0 To ListaGrupo.ListCount - 1
        If Left(ListaGrupo.List(A), 7) = TxtCodigo Then
            CarregaOk = False
            Exit Sub
        End If
    Next A
    '****************************************************************************************************************************
    If CarregaOk = True Then
        ListaGrupo.Clear
        SQL = " SELECT Codigo,NomeComplementar AS Nome,Capacidade,Ean,Ean13 FROM CadProduto"
        SQL = SQL + " WHERE "
        SQL = SQL + " Grupo = " + AspTip + TxtGrupo + AspTip
        SQL = SQL + " ORDER BY Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                ListaGrupo.AddItem (TblCons("Codigo") + " " + Left(TblCons("Nome") + Space(55), 55) + " " + Left(MNull(TblCons("Capacidade")) + Space(10), 10) + " " + MNull(TblCons("Ean13")) + " " + MNull(TblCons("Ean")))
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    CmdGrupo(0).Visible = True
    CmdGrupo(1).Visible = True
    CmdGrupo(2).Visible = True
    CmdGrupo(3).Visible = True
    ListaGrupo.Visible = True
    For A = 0 To ListaGrupo.ListCount - 1
        If TxtCodigo = Left(ListaGrupo.List(A), 7) Then
            ListaGrupo.TopIndex = A
            ListaGrupo.ListIndex = A
            Exit For
        End If
    Next A
End Sub
Private Sub CmdGrupo_Click(Index As Integer)
    IndexTab = TabNavegacao.Tab
    Screen.MousePointer = vbHourglass
    Gravar.Enabled = False
    CmdGrupo(0).Enabled = False
    CmdGrupo(1).Enabled = False
    CmdGrupo(2).Enabled = False
    CmdGrupo(3).Enabled = False
    ListaGrupo.BackColor = &HE0E0E0
    CmdGrupo(0).Picture = Image1(10)
    CmdGrupo(2).Picture = Image1(12)
    CmdGrupo(3).Picture = Image1(13)
    CmdGrupo(0).Enabled = False
    CmdGrupo(1).Enabled = False
    CmdGrupo(2).Enabled = False
    CmdGrupo(3).Enabled = False
    DoEvents
    If Index = 0 Or Index = 1 Or Index = 3 Then
        Gravar_Tabela
    End If
    If Index = 0 Then
        For A = 0 To ListaGrupo.ListCount - 1
            If TxtCodigo = Left(ListaGrupo.List(A), 7) Then Exit For
        Next A
        A = A - 1
        If A < 0 Then A = 0
        Codigo = Left(ListaGrupo.List(A), 7)
        DoEvents
        Ler_Tabela
        ListaGrupo.TopIndex = A
        ListaGrupo.ListIndex = A
    End If
    If Index = 2 Then
        CmdFechar.Visible = True
        CmdDemo.Visible = False
        TabNavegacao.Visible = False
        CmdGrupo(0).Visible = False
        CmdGrupo(1).Visible = False
        CmdGrupo(2).Visible = False
        CmdGrupo(3).Visible = False
        CmdOkEfetivar.Visible = False
        LblNavegacao.Visible = False
        ListaGrupo.Left = 200
        ListaGrupo.Top = 400
        ListaGrupo.Height = 4320
        ListaGrupo.Width = 10935
        Screen.MousePointer = 0
    End If
    If Index = 3 Then
        For A = 0 To ListaGrupo.ListCount - 1
            If TxtCodigo = Left(ListaGrupo.List(A), 7) Then Exit For
        Next A
        A = A + 1
        If A > ListaGrupo.ListCount - 1 Then A = ListaGrupo.ListCount - 1
        Codigo = Left(ListaGrupo.List(A), 7)
        DoEvents
        Ler_Tabela
        ListaGrupo.TopIndex = A
        ListaGrupo.ListIndex = A
    End If
    CmdGrupo(0).Enabled = True
    CmdGrupo(1).Enabled = True
    CmdGrupo(2).Enabled = True
    CmdGrupo(3).Enabled = True
    CmdGrupo(0).Caption = ""
    CmdGrupo(2).Caption = ""
    CmdGrupo(3).Caption = ""
    CmdGrupo(0).Picture = Image1(0)
    CmdGrupo(2).Picture = Image1(2)
    CmdGrupo(3).Picture = Image1(3)
    ListaGrupo.BackColor = &HFFDFFB
    TabNavegacao.Tab = IndexTab
End Sub
Private Sub CmdFechar_Click()
    CmdFechar.Visible = False
    CmdDemo.Visible = True
    TabNavegacao.Visible = True
    CmdGrupo(0).Visible = True
    CmdGrupo(1).Visible = True
    CmdGrupo(2).Visible = True
    CmdGrupo(3).Visible = True
    CmdOkEfetivar.Visible = True
    LblNavegacao.Visible = True
    ListaGrupo.Top = 4720
    ListaGrupo.Left = 2200
    ListaGrupo.Height = 390
    ListaGrupo.Width = 7800
    ListaGrupo.TopIndex = Index
    ListaGrupo.ListIndex = Index
End Sub
Private Sub ListaGrupo_DblClick()
    Screen.MousePointer = vbHourglass
    Gravar_Tabela
    Index = ListaGrupo.ListIndex
    TabNavegacao.Visible = True
    CmdGrupo(0).Visible = True
    CmdGrupo(1).Visible = True
    CmdGrupo(2).Visible = True
    CmdGrupo(3).Visible = True
    CmdOkEfetivar.Visible = True
    LblNavegacao.Visible = True
    ListaGrupo.Top = 4720
    ListaGrupo.Left = 2200
    ListaGrupo.Height = 390
    ListaGrupo.Width = 7800
    ListaGrupo.TopIndex = Index
    ListaGrupo.ListIndex = Index
    TxtCodigo = Left(ListaGrupo.List(ListaGrupo.ListIndex), 7)
    Codigo = Left(ListaGrupo.List(ListaGrupo.ListIndex), 7)
    DoEvents
    Ler_Tabela
End Sub
'*********************************************************************************************************************************
'************************************************** CUSTO PRATICADO **************************************************************
'*********************************************************************************************************************************
Private Sub GeraCusto()
    Screen.MousePointer = vbHourglass
    Titulo = Me.Caption
    '****************************************************************************************************************************
    SQL = " SELECT "
    SQL = SQL + "ReposicaoCx" + ", " + Chr(13)
    SQL = SQL + "Reposicao" + ", " + Chr(13)
    SQL = SQL + "CustoBase" + ", " + Chr(13)
    SQL = SQL + "FreteTipo" + ", " + Chr(13)
    SQL = SQL + "Frete" + ", " + Chr(13)
    SQL = SQL + "FreteValor" + ", " + Chr(13)
    SQL = SQL + "Ipi" + ", " + Chr(13)
    SQL = SQL + "IpiValor" + ", " + Chr(13)
    SQL = SQL + "Icm" + ", " + Chr(13)
    SQL = SQL + "IcmValor" + ", " + Chr(13)
    SQL = SQL + "Desconto" + ", " + Chr(13)
    SQL = SQL + "DescontoValor" + ", " + Chr(13)
    SQL = SQL + "DescontoNf" + ", " + Chr(13)
    SQL = SQL + "DescontoMercadoria" + ", " + Chr(13)
    SQL = SQL + "CustoFinal" + ", " + Chr(13)
    SQL = SQL + "CustoIcms" + ", " + Chr(13)
    SQL = SQL + "CustoPrazo" + ", " + Chr(13)
    SQL = SQL + "CustoVista" + ", " + Chr(13)
    SQL = SQL + "CustoDevolucao" + ", " + Chr(13)
    SQL = SQL + "CustoTransferencia" + ", " + Chr(13)
    SQL = SQL + "Margem" + ", " + Chr(13)
    SQL = SQL + "Venda" + "  " + Chr(13)
    SQL = SQL + "FROM CadProduto" + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblConsProd = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Margem = MVal(TblConsProd("Margem"))
    '****************************************************************************************************************************
    If TipoOracle = "VAREJO" Then
        If Margem <= 0 Then
            SQL = " SELECT Margem FROM " + Chr(13)
            SQL = SQL + "        (" + Chr(13)
            SQL = SQL + "        SELECT Margem FROM CadProdutoCusto" + Chr(13)
            SQL = SQL + "        WHERE Empresa = " + MSqlStr("01") + Chr(13)
            SQL = SQL + "        AND   Codigo  = " + MSqlStr(TxtCodigo) + Chr(13)
            SQL = SQL + "        AND   Data  <= " + MSqlDat(Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")) + Chr(13)
            SQL = SQL + "        AND   Margem  > 0 " + Chr(13)
            SQL = SQL + "        ORDER BY " + Chr(13)
            SQL = SQL + "        Data DESC " + Chr(13)
            SQL = SQL + "        )" + Chr(13)
            SQL = SQL + " WHERE ROWNUM = 1"
            Set TblConsMargem = AbreTabela.SqlSELECT(SQL)
            Margem = MVal(TblConsMargem("Margem"))
            Set TblConsMargem = Nothing
            '********************************************************************************************************************
        End If
    End If
    '****************************************************************************************************************************
    SQL = " SELECT Codigo FROM CadEmpresa"
    SQL = SQL + " WHERE Codigo BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("45")
    '*****************************************************************************************************************************
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + " AND  Codigo = " + MSqlStr("36")
        Else
           SQL = SQL + " AND  Codigo <> " + MSqlStr("36")
        End If
    End If
    '*****************************************************************************************************************************
    SQL = SQL + " AND Codigo NOT IN (SELECT Empresa FROM CadProdutoCustoTmp)"
    SQL = SQL + " ORDER BY Codigo"
    Set TblConsEmp = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsEmp.EOF) Then
        TblConsEmp.MoveFirst
        MascMsg = "": MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
        While Not (TblConsEmp.EOF)
            Me.Caption = Titulo + " Gerando Custo para a Empresa : " + TblConsEmp("Codigo")
            SQL = " INSERT INTO CadProdutoCustoTmp (" + Chr(13)
            SQL = SQL + "Codigo" + ", " + Chr(13)
            SQL = SQL + "Empresa" + ", " + Chr(13)
            SQL = SQL + "Data" + ", " + Chr(13)
            SQL = SQL + "ReposicaoCx" + ", " + Chr(13)
            SQL = SQL + "ReposicaoUn" + ", " + Chr(13)
            SQL = SQL + "ReducaoCustoBase" + ", " + Chr(13)
            SQL = SQL + "FreteTipo" + ", " + Chr(13)
            SQL = SQL + "Frete" + ", " + Chr(13)
            SQL = SQL + "FreteValor" + ", " + Chr(13)
            SQL = SQL + "Ipi" + ", " + Chr(13)
            SQL = SQL + "IpiValor" + ", " + Chr(13)
            SQL = SQL + "Icms" + ", " + Chr(13)
            SQL = SQL + "IcmsValor" + ", " + Chr(13)
            SQL = SQL + "Desconto" + ", " + Chr(13)
            SQL = SQL + "DescontoValor" + ", " + Chr(13)
            SQL = SQL + "DescontoNf" + ", " + Chr(13)
            SQL = SQL + "DescontoMercadoria" + ", " + Chr(13)
            SQL = SQL + "CustoFinal" + ", " + Chr(13)
            SQL = SQL + "CustoIcms" + ", " + Chr(13)
            SQL = SQL + "CustoPrazo" + ", " + Chr(13)
            SQL = SQL + "CustoVista" + ", " + Chr(13)
            SQL = SQL + "CustoDevolucao" + ", " + Chr(13)
            SQL = SQL + "CustoTransferencia" + ", " + Chr(13)
            SQL = SQL + "Margem" + ", " + Chr(13)
            SQL = SQL + "Venda" + ", " + Chr(13)
            SQL = SQL + "Praticado" + ", " + Chr(13)
            SQL = SQL + "Usuario" + ", " + Chr(13)
            SQL = SQL + "Ocorrencia" + ", " + Chr(13)
            SQL = SQL + "Operacional" + ") " + Chr(13)
            SQL = SQL + "VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
            SQL = SQL + MSqlStr(TblConsEmp("Codigo")) + ", " + Chr(13)
            SQL = SQL + MascRetSql + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("ReposicaoCx")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("Reposicao")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("CustoBase")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("FreteTipo")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("Frete")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("FreteValor")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("Ipi")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("IpiValor")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("Icm")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("IcmValor")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("Desconto")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("DescontoValor")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("DescontoNf")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("DescontoMercadoria")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("CustoFinal")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("CustoIcms")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("CustoPrazo")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("CustoVista")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("CustoDevolucao")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("CustoTransferencia")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(Margem) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("Venda")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("Venda")) + ", " + Chr(13)
            SQL = SQL + MSqlStr(UsuarioOracle) + ", " + Chr(13)
            SQL = SQL + AspTip + "IMPORTAÇÃO CADASTRO PRODUTO-AE" + AspTip + ", " + Chr(13)
            SQL = SQL + MSqlNum(CustoOper(TblConsEmp("Codigo"))) + " ) " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            TblConsEmp.MoveNext
        Wend
    End If
1000
    Set TblConsEmp = Nothing
    Set TblConsProd = Nothing
    Me.Caption = Titulo
    Screen.MousePointer = 0
End Sub
'*********************************************************************************************************************************
'************************************************** VALIDADE *********************************************************************
'*********************************************************************************************************************************
Private Sub GeraValidade()
    Screen.MousePointer = vbHourglass
    Titulo = Me.Caption
    SQL = " SELECT Codigo FROM CadEmpresa"
    SQL = SQL + " WHERE Codigo BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("45")
    '*****************************************************************************************************************************
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + " AND  Codigo = " + MSqlStr("36")
        Else
           SQL = SQL + " AND  Codigo <> " + MSqlStr("36")
        End If
    End If
    '*****************************************************************************************************************************
    SQL = SQL + " AND Codigo NOT IN (SELECT Empresa FROM CadProdutoValidadeTmp)"
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Me.Caption = Titulo + " Gerando Validade para a Empresa : " + TblCons("Codigo")
            SQL = " INSERT INTO CadProdutoValidadeTmp (" + Chr(13)
            SQL = SQL + "Codigo" + ", " + Chr(13)
            SQL = SQL + "Empresa" + ") " + Chr(13)
            SQL = SQL + "VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
            SQL = SQL + AspTip + TblCons("Codigo") + AspTip + ") " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Me.Caption = Titulo
    Screen.MousePointer = 0
End Sub
'*********************************************************************************************************************************
'************************************************** MIX **************************************************************************
'*********************************************************************************************************************************
Private Sub GeraMix()
    Screen.MousePointer = vbHourglass
    Titulo = Me.Caption
    SQL = " SELECT Codigo FROM CadEmpresa"
    SQL = SQL + " WHERE Codigo BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("45")
    '*****************************************************************************************************************************
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + " AND  Codigo = " + MSqlStr("36")
        Else
           SQL = SQL + " AND  Codigo <> " + MSqlStr("36")
        End If
    End If
    '*****************************************************************************************************************************
    SQL = SQL + " AND Codigo NOT IN (SELECT Empresa FROM CadProdutoMixTmp)"
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Me.Caption = Titulo + " Gerando Mix para a Empresa : " + TblCons("Codigo")
            SQL = " INSERT INTO CadProdutoMixTmp (" + Chr(13)
            SQL = SQL + "Codigo" + ", " + Chr(13)
            SQL = SQL + "Empresa" + ") " + Chr(13)
            SQL = SQL + "VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
            SQL = SQL + AspTip + TblCons("Codigo") + AspTip + ") " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Me.Caption = Titulo
    Screen.MousePointer = 0
End Sub
'*********************************************************************************************************************************
'************************************************** ARMAZENAGEM ******************************************************************
'*********************************************************************************************************************************
Private Sub GeraArmazenagem()
    Screen.MousePointer = vbHourglass
    Titulo = Me.Caption
    SQL = " SELECT Codigo FROM CadEmpresa"
    SQL = SQL + " WHERE Codigo BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("45")
    '*****************************************************************************************************************************
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + " AND  Codigo = " + MSqlStr("36")
        Else
           SQL = SQL + " AND  Codigo <> " + MSqlStr("36")
        End If
    End If
    '*****************************************************************************************************************************
    SQL = SQL + " AND Codigo NOT IN (SELECT Empresa FROM CadProdutoArmazenagemTmp)"
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Me.Caption = Titulo + " Gerando Armazenagem para a Empresa : " + TblCons("Codigo")
            SQL = " INSERT INTO CadProdutoArmazenagemTmp (" + Chr(13)
            SQL = SQL + "Codigo" + ", " + Chr(13)
            SQL = SQL + "Empresa" + ") " + Chr(13)
            SQL = SQL + "VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
            SQL = SQL + AspTip + TblCons("Codigo") + AspTip + ") " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Me.Caption = Titulo
    Screen.MousePointer = 0
End Sub
'*********************************************************************************************************************************
'************************************************** CAMPANHA *********************************************************************
'*********************************************************************************************************************************
Private Sub GeraCampanha()
    Screen.MousePointer = vbHourglass
    Titulo = Me.Caption
    SQL = " SELECT Codigo FROM CadEmpresa"
    SQL = SQL + " WHERE Codigo BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("45")
    '*****************************************************************************************************************************
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + " AND  Codigo = " + MSqlStr("36")
        Else
           SQL = SQL + " AND  Codigo <> " + MSqlStr("36")
        End If
    End If
    '*****************************************************************************************************************************
    SQL = SQL + " AND Codigo NOT IN (SELECT Empresa FROM CadProdutoCampanhaTmp)"
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Me.Caption = Titulo + " Gerando Campanha para a Empresa : " + TblCons("Codigo")
            SQL = " INSERT INTO CadProdutoCampanhaTmp (" + Chr(13)
            SQL = SQL + "Codigo" + ", " + Chr(13)
            SQL = SQL + "Empresa" + ") " + Chr(13)
            SQL = SQL + "VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
            SQL = SQL + AspTip + TblCons("Codigo") + AspTip + ") " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Me.Caption = Titulo
    Screen.MousePointer = 0
End Sub
'*********************************************************************************************************************************
'************************************************** DEMANDA **********************************************************************
'*********************************************************************************************************************************
Private Sub GeraDemanda()
    Screen.MousePointer = vbHourglass
    Titulo = Me.Caption
    SQL = " SELECT Codigo FROM CadEmpresa"
    SQL = SQL + " WHERE Codigo BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("45")
    '*****************************************************************************************************************************
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + " AND  Codigo = " + MSqlStr("36")
        Else
           SQL = SQL + " AND  Codigo <> " + MSqlStr("36")
        End If
    End If
    '*****************************************************************************************************************************
    SQL = SQL + " AND Codigo NOT IN (SELECT Empresa FROM CadProdutoDemandaTmp)"
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Me.Caption = Titulo + " Gerando Demanda para a Empresa : " + TblCons("Codigo")
            SQL = " INSERT INTO CadProdutoDemandaTmp (" + Chr(13)
            SQL = SQL + "Codigo" + ", " + Chr(13)
            SQL = SQL + "Empresa" + ") " + Chr(13)
            SQL = SQL + "VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
            SQL = SQL + AspTip + TblCons("Codigo") + AspTip + ") " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Me.Caption = Titulo
    Screen.MousePointer = 0
End Sub
'*********************************************************************************************************************************
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtCodigo Then Exit Sub
    '****************************************************************************************************************************
    SQL = " UPDATE  CadProdutoCusto  C  SET" + Chr(13)
    SQL = SQL + " C.ReposicaoCx = (SELECT" + Chr(13)
    SQL = SQL + "                  TRUNC(A.ReposicaoUn * B.CompraFator  / B.ConversorFator * 100 + .5 ) /100" + Chr(13)
    SQL = SQL + "                  FROM CadProdutoCusto A, CadProduto B" + Chr(13)
    SQL = SQL + "                  WHERE A.Codigo = B.Codigo" + Chr(13)
    SQL = SQL + "                  AND TRUNC(A.ReposicaoUn * B.CompraFator / B.ConversorFator  * 100 + .5 ) /100 <> A.ReposicaoCx" + Chr(13)
    SQL = SQL + "                  AND A.Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + "                  AND A.Empresa = C.Empresa" + Chr(13)
    SQL = SQL + "                  AND A.Data = C.Data" + Chr(13)
    SQL = SQL + "                  AND A.Codigo = C.Codigo" + Chr(13)
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + "                  AND A.Empresa = " + MSqlStr("36") + Chr(13)
        Else
           SQL = SQL + "                  AND A.Empresa  <> " + MSqlStr("36") + Chr(13)
        End If
    End If
    SQL = SQL + "                  )" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " EXISTS" + Chr(13)
    SQL = SQL + "                (SELECT 1 " + Chr(13)
    SQL = SQL + "                 FROM CadProdutoCusto D, CadProduto E" + Chr(13)
    SQL = SQL + "                 WHERE D.Codigo = E.Codigo" + Chr(13)
    SQL = SQL + "                 AND TRUNC(D.ReposicaoUn * E.CompraFator / E.ConversorFator  * 100 + .5 ) /100 <> D.ReposicaoCx" + Chr(13)
    SQL = SQL + "                 AND D.Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + "                 AND D.Empresa = C.Empresa" + Chr(13)
    SQL = SQL + "                 AND D.Data = C.Data" + Chr(13)
    SQL = SQL + "                 AND D.Codigo = C.Codigo" + Chr(13)
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + "                  AND D.Empresa = " + MSqlStr("36") + Chr(13)
        Else
           SQL = SQL + "                  AND D.Empresa  <> " + MSqlStr("36") + Chr(13)
        End If
    End If
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " C.Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    TabelaCriada = TxtCodigo
    '****************************************************************************************************************************
    '********************************************* AJUSTANDO MARGEM ZERADAS *****************************************************
    '****************************************************************************************************************************
    If TipoOracle = "VAREJO" Then
        SQL = " SELECT COUNT(*) " + Chr(13)
        SQL = SQL + " FROM CadProdutoCusto" + Chr(13)
        SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
        SQL = SQL + " AND   (Empresa,Data) IN(" + Chr(13)
        SQL = SQL + "                   SELECT Empresa,MAX(Data) FROM CadProdutoCusto" + Chr(13)
        SQL = SQL + "                   WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
        SQL = SQL + "                   AND   Margem =  0 " + Chr(13)
        If CaminhoCliente = "SAVEG" Then
            If TblWorkEmp("Empresa") = "36" Then
               SQL = SQL + "                   AND   Empresa = " + MSqlStr("36") + Chr(13)
            Else
               SQL = SQL + "                   AND   Empresa  <> " + MSqlStr("36") + Chr(13)
            End If
        End If
        SQL = SQL + "                   GROUP BY Empresa" + Chr(13)
        SQL = SQL + "                  )"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) <> 0 Then
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = " SELECT Margem FROM " + Chr(13)
            SQL = SQL + "        (" + Chr(13)
            SQL = SQL + "        SELECT Margem FROM CadProdutoCusto" + Chr(13)
            SQL = SQL + "        WHERE Empresa = " + MSqlStr("01") + Chr(13)
            SQL = SQL + "        AND   Codigo  = " + MSqlStr(TxtCodigo) + Chr(13)
            SQL = SQL + "        AND   Data  <= " + MSqlDat(Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")) + Chr(13)
            SQL = SQL + "        AND   Margem  > 0 " + Chr(13)
            If CaminhoCliente = "SAVEG" Then
                If TblWorkEmp("Empresa") = "36" Then
                   SQL = SQL + "        AND   Empresa = " + MSqlStr("36") + Chr(13)
                Else
                   SQL = SQL + "        AND   Empresa  <> " + MSqlStr("36") + Chr(13)
                End If
            End If
            SQL = SQL + "        ORDER BY " + Chr(13)
            SQL = SQL + "        Data DESC " + Chr(13)
            SQL = SQL + "        )" + Chr(13)
            SQL = SQL + " WHERE ROWNUM = 1"
            Set TblConsMar = AbreTabela.SqlSELECT(SQL)
            Margem = MVal(TblConsMar("Margem"))
            Set TblConsMar = Nothing
            '********************************************************************************************************************
            If Margem > 0 Then
                SQL = " SELECT ROWID ,CustoFinal" + Chr(13)
                SQL = SQL + " FROM CadProdutoCusto" + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
                SQL = SQL + " AND   (Empresa,Data) IN(" + Chr(13)
                SQL = SQL + "                   SELECT Empresa,MAX(Data) FROM CadProdutoCusto" + Chr(13)
                SQL = SQL + "                   WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
                If CaminhoCliente = "SAVEG" Then
                    If TblWorkEmp("Empresa") = "36" Then
                       SQL = SQL + "                   AND   Empresa = " + MSqlStr("36") + Chr(13)
                    Else
                       SQL = SQL + "                   AND   Empresa  <> " + MSqlStr("36") + Chr(13)
                    End If
                End If
                SQL = SQL + "                   GROUP BY Empresa" + Chr(13)
                SQL = SQL + "                  )"
                Set TblConsId = AbreTabela.SqlSELECT(SQL)
                Set TblConsId = AbreTabela.SqlSELECT(SQL)
                While Not (TblConsId.EOF)
                    CustoFinal = MNull(TblConsId("CustoFinal"))
                    If LogMar <> "" Then
                        VlrVenda = Fix(((CustoFinal) * (1 + (Margem / 100))) * 100 + 0.5) / 100
                    Else
                        If (1 - (Margem / 100)) <> 0 Then
                            VlrVenda = Fix(((CustoFinal) / (1 - (Margem / 100))) * 100 + 0.5) / 100
                        End If
                    End If
                    '************************************************************************************************************
                    SQL = " UPDATE CadProdutoCusto SET " + Chr(13)
                    SQL = SQL + " Margem = " + MSqlNum(Margem) + "," + Chr(13)
                    SQL = SQL + " Venda = " + MSqlNum(VlrVenda) + " " + Chr(13)
                    SQL = SQL + " WHERE ROWID = " + AspTip + TblConsId("ROWID") + AspTip
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    TblConsId.MoveNext
                Wend
                Set TblConsId = Nothing
            End If
        End If
    End If
    '****************************************************************************************************************************
    '********************************************* CUSTO PRATICADO **************************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoCustoTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT * " + Chr(13)
    SQL = SQL + " FROM CadProdutoCusto" + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + " AND   (Empresa,Data) IN(" + Chr(13)
    SQL = SQL + "                   SELECT Empresa,MAX(Data) FROM CadProdutoCusto" + Chr(13)
    SQL = SQL + "                   WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + "                   AND   Empresa = " + MSqlStr("36") + Chr(13)
        Else
           SQL = SQL + "                   AND   Empresa  <> " + MSqlStr("36") + Chr(13)
        End If
    End If
    SQL = SQL + "                   GROUP BY Empresa" + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
    SQL = SQL + "ORDER BY Empresa"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* PROMOÇÃO *********************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoPromocao" + Chr(13)
    SQL = SQL + " WHERE  Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + " AND NVL(Promocao,0) = 0 "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoPromocaoTmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoPromocaoTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT * " + Chr(13)
    SQL = SQL + " FROM CadProdutoPromocao" + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + " AND   (Empresa,PromocaoInicio) IN(" + Chr(13)
    SQL = SQL + "                   SELECT Empresa,MAX(PromocaoInicio) FROM CadProdutoPromocao" + Chr(13)
    SQL = SQL + "                   WHERE  Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + "                   AND   Empresa = " + MSqlStr("36") + Chr(13)
        Else
           SQL = SQL + "                   AND   Empresa  <> " + MSqlStr("36") + Chr(13)
        End If
    End If
    SQL = SQL + "                   GROUP BY Empresa" + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
    SQL = SQL + " AND Promocao > 0 " + Chr(13)
    SQL = SQL + " ORDER BY Empresa"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* VALIDADE *********************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoValidadeTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoValidadeTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  CadProdutoValidade " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo)
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + " AND   Empresa = " + MSqlStr("36") + Chr(13)
        Else
           SQL = SQL + " AND   Empresa  <> " + MSqlStr("36") + Chr(13)
        End If
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* MIX **************************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoMixTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoMixTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  CadProdutoMix " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo)
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + " AND   Empresa = " + MSqlStr("36") + Chr(13)
        Else
           SQL = SQL + " AND   Empresa  <> " + MSqlStr("36") + Chr(13)
        End If
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* ARMAZENAGEM ******************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoArmazenagemTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoArmazenagemTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  CadProdutoArmazenagem " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo)
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + " AND   Empresa = " + MSqlStr("36") + Chr(13)
        Else
           SQL = SQL + " AND   Empresa  <> " + MSqlStr("36") + Chr(13)
        End If
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* CAMPANHA *********************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoCampanhaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoCampanhaTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  CadProdutoCampanha " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo)
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + " AND   Empresa = " + MSqlStr("36") + Chr(13)
        Else
           SQL = SQL + " AND   Empresa  <> " + MSqlStr("36") + Chr(13)
        End If
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* DEMANDA **********************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoDemandaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoDemandaTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  CadProdutoDemanda " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo)
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + " AND   Empresa = " + MSqlStr("36") + Chr(13)
        Else
           SQL = SQL + " AND   Empresa  <> " + MSqlStr("36") + Chr(13)
        End If
    End If
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub Botao_Gravar()
    If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub Gravar_Tabela()
    If AlterouGelado = True Then
        '************************************************************************************************************************
        SQL = "UPDATE CadProduto SET " + Chr(13)
        SQL = SQL + " Promocao = " + MSqlNum(TxtPromocao) + ", " + Chr(13)
        SQL = SQL + " CoefPreco = " + MSqlNum(TxtCoefPreco) + Chr(13)
        SQL = SQL + " WHERE Codigo " + Vinculo_Codigo(TxtCodigo, "CadProduto")
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        AlterouGelado = False
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    Dim DataBase As String
    SQL = " SELECT MAX(Data) AS Data FROM CadProdutoCustoTmp" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblCons("Data")) Then
        Set TblCons = Nothing
        Exit Sub
    End If
    '****************************************************************************************************************************
    DataBase = Format(CDate(TblCons("Data")), "DD/MM/YYYY")
    '****************************************************************************************************************************
    Set TblCons = Nothing
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    IgualarMargem = False
    If AlterouMargem = True Then
        Me.Hide: Msg = MsgBox("Deseja Igualar a Margem ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção"): Me.Show: DoEvents
        If Msg = vbYes Then IgualarMargem = True
    End If
    '****************************************************************************************************************************
    '********************************************* CUSTO PRATICADO **************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadProdutoCustoTmp" + Chr(13)
    SQL = SQL + " WHERE Data = " + MSqlDat(DataBase)
    Set TblConsTmp = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsTmp.EOF) Then
        TblConsTmp.MoveFirst
        While Not (TblConsTmp.EOF)
            SQL = " DELETE CadProdutoCusto" + Chr(13)
            SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsTmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Data = " + MSqlDat(TblConsTmp("Data"))
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " INSERT INTO CadProdutoCusto NOLOGGING " + Chr(13)
            SQL = SQL + " SELECT * FROM CadProdutoCustoTmp " + Chr(13)
            SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsTmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Data = " + MSqlDat(TblConsTmp("Data"))
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblConsTmp.MoveNext
        Wend
    End If
    Set TblConsTmp = Nothing
    '****************************************************************************************************************************
    '********************************************* VALIDADE *********************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE FROM CadProdutoValidade WHERE Codigo = " + MSqlStr(TxtCodigo)
    '****************************************************************************************************************************
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + " AND  Empresa = " + MSqlStr("36")
        Else
           SQL = SQL + " AND  Empresa <> " + MSqlStr("36")
        End If
    End If
    '****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoValidade "
    SQL = SQL + " SELECT * FROM CadProdutoValidadeTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* MIX **************************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE FROM CadProdutoMix WHERE Codigo = " + MSqlStr(TxtCodigo)
    '****************************************************************************************************************************
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + " AND  Empresa = " + MSqlStr("36")
        Else
           SQL = SQL + " AND  Empresa <> " + MSqlStr("36")
        End If
    End If
    '****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoMix "
    SQL = SQL + " SELECT * FROM CadProdutoMixTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* ARMAZENAGEM ******************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE FROM CadProdutoArmazenagem WHERE Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoArmazenagem "
    SQL = SQL + " SELECT * FROM CadProdutoArmazenagemTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* CAMPANHA *********************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE FROM CadProdutoCampanha WHERE Codigo = " + MSqlStr(TxtCodigo)
    '****************************************************************************************************************************
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + " AND  Empresa = " + MSqlStr("36")
        Else
           SQL = SQL + " AND  Empresa <> " + MSqlStr("36")
        End If
    End If
    '****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoCampanha "
    SQL = SQL + " SELECT * FROM CadProdutoCampanhaTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* DEMANDA **********************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE FROM CadProdutoDemanda WHERE Codigo = " + MSqlStr(TxtCodigo)
    '****************************************************************************************************************************
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + " AND  Empresa = " + MSqlStr("36")
        Else
           SQL = SQL + " AND  Empresa <> " + MSqlStr("36")
        End If
    End If
    '****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoDemanda "
    SQL = SQL + " SELECT * FROM CadProdutoDemandaTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* CADPRODUTO *******************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT * "
    SQL = SQL + " FROM CadProdutoCustoTmp" + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr("01") + Chr(13)
    SQL = SQL + " AND   Data IN (SELECT Max(Data) " + Chr(13)
    SQL = SQL + "                FROM   CadProdutoCustoTmp" + Chr(13)
    SQL = SQL + "                WHERE  Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + "                AND    Empresa = " + MSqlStr("01") + Chr(13)
    SQL = SQL + "               )"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE CadProduto SET " + Chr(13)
    SQL = SQL + " ReposicaoCx = " + MSqlNum(TblCons("ReposicaoCx")) + ", " + Chr(13)
    SQL = SQL + " Reposicao = " + MSqlNum(TblCons("ReposicaoUn")) + ", " + Chr(13)
    SQL = SQL + " CustoBase = " + MSqlNum(TblCons("ReducaoCustoBase")) + ", " + Chr(13)
    SQL = SQL + " FreteTipo = " + MSqlNum(TblCons("FreteTipo")) + ", " + Chr(13)
    SQL = SQL + " Frete = " + MSqlNum(TblCons("Frete")) + ", " + Chr(13)
    SQL = SQL + " FreteValor = " + MSqlNum(TblCons("FreteValor")) + ", " + Chr(13)
    SQL = SQL + " Ipi = " + MSqlNum(TblCons("Ipi")) + ", " + Chr(13)
    SQL = SQL + " IpIvaLor = " + MSqlNum(TblCons("IpIvaLor")) + ", " + Chr(13)
    SQL = SQL + " Icm = " + MSqlNum(TblCons("Icms")) + ", " + Chr(13)
    SQL = SQL + " IcmValor = " + MSqlNum(TblCons("IcmsValor")) + ", " + Chr(13)
    SQL = SQL + " Desconto = " + MSqlNum(TblCons("Desconto")) + ", " + Chr(13)
    SQL = SQL + " DescontoValor = " + MSqlNum(TblCons("DescontoValor")) + ", " + Chr(13)
    SQL = SQL + " DescontoNf = " + MSqlNum(TblCons("DescontoNf")) + ", " + Chr(13)
    SQL = SQL + " DescontoMercadoria = " + MSqlNum(TblCons("DescontoMercadoria")) + ", " + Chr(13)
    SQL = SQL + " CustoFinal = " + MSqlNum(TblCons("CustoFinal")) + ", " + Chr(13)
    SQL = SQL + " CustoIcms = " + MSqlNum(TblCons("CustoIcms")) + ", " + Chr(13)
    SQL = SQL + " CustoPrazo = " + MSqlNum(TblCons("CustoPrazo")) + ", " + Chr(13)
    SQL = SQL + " CustoVista = " + MSqlNum(TblCons("CustoVista")) + ", " + Chr(13)
    SQL = SQL + " CustoDevolucao = " + MSqlNum(TblCons("CustoDevolucao")) + ", " + Chr(13)
    SQL = SQL + " CustoTransferencia = " + MSqlNum(TblCons("CustoTransferencia")) + ", " + Chr(13)
    SQL = SQL + " Margem = " + MSqlNum(TblCons("Margem")) + ", " + Chr(13)
    SQL = SQL + " Venda = " + MSqlNum(TblCons("Venda")) + "  " + Chr(13)
    SQL = SQL + " WHERE Codigo " + Vinculo_Codigo(TxtCodigo, "CadProduto")
    AbreTabela.SqlSELECT (SQL)
    Set TblCons = Nothing
    Titulo = Me.Caption
    '****************************************************************************************************************************
    '********************************************* AJUSTANDO VINCULOS ***********************************************************
    '****************************************************************************************************************************
    SQL = " SELECT Codigo FROM CadProduto" + Chr(13)
    SQL = SQL + " WHERE Codigo" + Vinculo_Codigo(TxtCodigo, "CadProduto") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '********************************************************************************************************************
            SQL = " UPDATE CadProdutoCustoTmp SET" + Chr(13)
            SQL = SQL + " Codigo = " + MSqlStr(TblCons("Codigo")) + Chr(13)
            SQL = SQL + " WHERE Data = " + MSqlDat(DataBase)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " SELECT * FROM CadProdutoCustoTmp" + Chr(13)
            SQL = SQL + " WHERE Data = " + MSqlDat(DataBase)
            Set TblConsCusto = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsCusto.EOF) Then
                TblConsCusto.MoveFirst
                While Not (TblConsCusto.EOF)
                    If TblConsCusto("Codigo") <> TxtCodigo Then
                        Me.Caption = "Ajustando dados para o Produto : " + TblConsCusto("Codigo") + "    Empresa : " + TblConsCusto("Empresa")
                        SQL = " DELETE CadProdutoCusto" + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsCusto("Codigo")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsCusto("Empresa")) + Chr(13)
                        SQL = SQL + " AND   Data = " + MSqlDat(TblConsCusto("Data"))
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                        SQL = " INSERT INTO CadProdutoCusto NOLOGGING " + Chr(13)
                        SQL = SQL + " SELECT * FROM CadProdutoCustoTmp " + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsCusto("Codigo")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsCusto("Empresa")) + Chr(13)
                        SQL = SQL + " AND   Data = " + MSqlDat(TblConsCusto("Data"))
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                    End If
                    TblConsCusto.MoveNext
                Wend
            End If
            Set TblConsCusto = Nothing
            '********************************************************************************************************************
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " UPDATE CadProdutoCustoTmp SET" + Chr(13)
    SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + " WHERE Data = " + MSqlDat(DataBase)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT Codigo FROM CadProduto " + Chr(13)
    SQL = SQL + " WHERE Codigo" + Vinculo_Codigo(TxtCodigo, "CadProduto")
    Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsVinc.EOF) Then
        TblConsVinc.MoveFirst
        While Not (TblConsVinc.EOF)
            SQL = " UPDATE  CadProdutoCusto  C  SET" + Chr(13)
            SQL = SQL + " C.ReposicaoCx = (SELECT" + Chr(13)
            SQL = SQL + "                  TRUNC(A.ReposicaoUn * B.CompraFator / B.ConversorFator * 100 + .5 ) /100" + Chr(13)
            SQL = SQL + "                  FROM CadProdutoCusto A, CadProduto B" + Chr(13)
            SQL = SQL + "                  WHERE A.Codigo = B.Codigo" + Chr(13)
            SQL = SQL + "                  AND TRUNC(A.ReposicaoUn * B.CompraFator / B.ConversorFator * 100 + .5 ) /100 <> A.ReposicaoCx" + Chr(13)
            SQL = SQL + "                  AND A.Data = " + MSqlDat(DataBase) + Chr(13)
            SQL = SQL + "                  AND A.Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
            SQL = SQL + "                  AND A.Empresa = C.Empresa" + Chr(13)
            SQL = SQL + "                  AND A.Data = C.Data" + Chr(13)
            SQL = SQL + "                  AND A.Codigo = C.Codigo" + Chr(13)
            SQL = SQL + "               )" + Chr(13)
            SQL = SQL + " WHERE" + Chr(13)
            SQL = SQL + " EXISTS" + Chr(13)
            SQL = SQL + "                (SELECT 1 " + Chr(13)
            SQL = SQL + "                 FROM CadProdutoCusto D, CadProduto E" + Chr(13)
            SQL = SQL + "                 WHERE D.Codigo = E.Codigo" + Chr(13)
            SQL = SQL + "                 AND TRUNC(D.ReposicaoUn * E.CompraFator / E.ConversorFator  * 100 + .5 ) /100 <> D.ReposicaoCx" + Chr(13)
            SQL = SQL + "                 AND D.Data = " + MSqlDat(DataBase) + Chr(13)
            SQL = SQL + "                 AND D.Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
            SQL = SQL + "                 AND D.Empresa = C.Empresa" + Chr(13)
            SQL = SQL + "                 AND D.Data = C.Data" + Chr(13)
            SQL = SQL + "                 AND D.Codigo = C.Codigo" + Chr(13)
            SQL = SQL + "                 )" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " C.Codigo = " + MSqlStr(TblConsVinc("Codigo"))
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblConsVinc.MoveNext
        Wend
    End If
    Set TblConsVinc = Nothing
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If TipoOracle = "VAREJO" Then
        '************************************************************************************************************************
        '***************************************** FLAG EMPRESA *****************************************************************
        '************************************************************************************************************************
        SQL = " DELETE SicFlagPreco " + Chr(13)
        SQL = SQL + " WHERE Data >=" + MSqlDat(TblWorkEmp("Data"))
        '************************************************************************************************************************
         If CaminhoCliente = "SAVEG" Then
             If TblWorkEmp("Empresa") = "36" Then
                SQL = SQL + " AND  Empresa = " + MSqlStr("36")
             Else
                SQL = SQL + " AND  Empresa <> " + MSqlStr("36")
             End If
         End If
        '************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " INSERT INTO SicFlagPreco (Empresa,Data) " + Chr(13)
        SQL = SQL + " SELECT Empresa,Data " + Chr(13)
        SQL = SQL + " FROM  CadProdutoCusto " + Chr(13)
        SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
        SQL = SQL + " AND   Data >=" + MSqlDat(TblWorkEmp("Data"))
        '************************************************************************************************************************
         If CaminhoCliente = "SAVEG" Then
             If TblWorkEmp("Empresa") = "36" Then
                SQL = SQL + " AND  Empresa = " + MSqlStr("36")
             Else
                SQL = SQL + " AND  Empresa <> " + MSqlStr("36")
             End If
         End If
        '************************************************************************************************************************
         AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Arquivo.CommitTrans
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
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
        CmdAtualizar.Visible = True
        Opcao = "C"
        Desativa_Botao
        Gravar.Visible = False
        Primeiro.Visible = True
        Anterior.Visible = True
        Proximo.Visible = True
        Ultimo.Visible = True
        OptCodigo.Visible = True
        OptEspecie.Visible = True
        Navega.Visible = True
        OptCodigo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        FrmRelCadProduto.Show
        Unload Me
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadProduto.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
    If Button.Key = "CmdExportar" Then
        ExportarVarejo
    End If
    If Button.Key = "CmdArredonda" Then
        LogTab = False
        FrmArredondamento.Show
    End If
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
    Me.Show: DoEvents
    TxtCodigo.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtCodigo_GotFocus()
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
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCodigo_LostFocus()
    If TxtCodigo = "" And FocoPoint = False Then
        On Error Resume Next
        TxtCodigo.SetFocus
        Exit Sub
    End If
    TxtCodigo.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCodigo) <> 0 Then
        If Len(TxtCodigo) = 8 Then
            SQL = " SELECT Codigo FROM CadProduto WHERE Classificacao = " + MSqlStr(TxtCodigo)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If (TblCons.EOF) Then
                MsgBox "Não Cadastrado", vbExclamation, "Atenção"
                Set TblCons = Nothing
                TxtCodigo.SetFocus
                Exit Sub
            Else
                TxtCodigo = TblCons("Codigo")
                Set TblCons = Nothing
            End If
        End If
    End If
    MascTip = "#####-#": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    Codigo = TxtCodigo
    '****************************************************************************************************************************
    If FocoPoint = True Then Exit Sub
    If TxtCodigo = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Lista,Setor,Ativo FROM CadProduto WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadProduto = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadProduto.EOF) Then
        Lista = MNull(TblCadProduto("Lista"))
        If Opcao = "V" Then
            Ler_Tabela
            Gravar.Visible = True
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        If Opcao = "A" Then
            Ler_Tabela
            If Dba = False Then
                If CaminhoCliente = "SAVEG" Then
                    If Opcao = "A" And TblCadProduto("Setor") <> "04" And Val(EmpresaFixa) <> 0 Then
                        MsgBox "Somente Consulta ou pela Matriz", vbExclamation, "Atenção"
                        TxtCodigo.SetFocus
                        Exit Sub
                    End If
                End If
            End If
            If IsNull(TblCadProduto("Ativo")) Then
                Me.Hide
                MsgBox "PRODUTO DESATIVADO" + Chr(13) + Chr(13) + "FAVOR NÃO UTILIZÁ-LO", vbExclamation, "Atenção"
                Me.Show
                DoEvents
            End If
            Exit Sub
        End If
    Else
        If Opcao = "A" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção"
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
1000
End Sub
Private Sub DescricaoClasse()
    On Error Resume Next
    SQL = " SELECT * FROM CadProdutoClasse WHERE Codigo = " + AspTip + TxtClasse + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblClasseDescricao.Caption = TblCons("Nome")
    Else
        LblClasseDescricao.Caption = ""
        If TxtClasse <> "" Then
            MsgBox "Classe não cadastrada", vbExclamation, "Atenção"
            TxtClasse.SetFocus
        End If
    End If
    Set TblCons = Nothing
    SQL = " SELECT * FROM CadProdutoEspecie WHERE Codigo = " + AspTip + Left(TxtClasse, 1) + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblEspecieDescricao.Caption = TblCons("Nome")
    Else
        LblEspecieDescricao.Caption = ""
    End If
    Set TblCons = Nothing
End Sub
Private Sub DescricaoGrupo()
    On Error Resume Next
    SQL = " SELECT * FROM CadProdutoGrupo WHERE Codigo = " + AspTip + TxtGrupo + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblGrupoDescricao.Caption = TblCons("Nome")
    Else
        LblGrupoDescricao.Caption = ""
        If TxtGrupo <> "" Then
            MsgBox "Grupo Não Cadastrado", vbExclamation, "Atenção"
            TxtGrupo.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub DescricaoVinculo()
    SQL = " SELECT * FROM CadProduto WHERE Codigo = " + MSqlStr(TxtVinculo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblVinculoDescricao.Caption = TblCons("Nome")
    Else
        LblVinculoDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtVinculo <> "" Then
                MsgBox "Não Cadastrado", vbExclamation, "Atenção"
                TxtVinculo.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub DescricaoEspecificacao()
    On Error Resume Next
    SQL = " SELECT * FROM CadProdutoEspecificacao WHERE Codigo = " + AspTip + TxtEspecificacao + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblEspecificacaoDescricao.Caption = TblCons("Nome")
    Else
        LblEspecificacaoDescricao.Caption = ""
        If TxtEspecificacao <> "" Then
            MsgBox "Especificação não cadastrada", vbExclamation, "Atenção"
            TxtEspecificacao.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub CmdDemo_Click()
    If TxtGridCusto(4) = "" Then GoTo 1000
    If TxtGridCusto(5) = "" Then TxtGridCusto(5) = "0"
    If TxtGridCusto(7) = "" Then GoTo 1000
    If TxtGridCusto(9) = "" Then GoTo 1000
    If TxtGridCusto(11) = "" Then GoTo 1000
    If TxtGridCusto(13) = "" Then GoTo 1000
    If TxtGridCusto(15) = "" Then GoTo 1000
    If TxtGridCusto(23) = "" Then TxtGridCusto(23) = "0"
    '****************************************************************************************************************************
    If TxtCreditoPisPer = "" Then TxtCreditoPisPer = "0"
    If TxtCreditoCofinsPer = "" Then TxtCreditoCofinsPer = "0"
    '****************************************************************************************************************************
    FrmCadProdutoDemonstrativo.Visible = True
    FrmCadProdutoDemonstrativo.Caption = "Custos , Vendas e Lucro Bruto : " + TxtGridCusto(1)
    CustoProduto (TxtGridCusto(0))
    Exit Sub
1000
    MsgBox "Selecione um Custo Para a Loja", vbExclamation, "Atenção"
    '****************************************************************************************************************************
    TabNavegacao.Tab = 4
    On Error Resume Next
    DBGridCusto.SetFocus
    '****************************************************************************************************************************
End Sub
Private Sub CmdCadProdutoFix_Click()
    Transfer = "CODIGO:" + TxtCodigo
    FrmCadProdutoCustoFix.Show
End Sub
Private Sub CmdArredondamento_Click()
    FrmArredondamento.Show
End Sub
Private Sub CmdOkEfetivar_Click()
    '****************************************************************************************************************************
    '********************************************* VALIDADE *********************************************************************
    '****************************************************************************************************************************
    For A = 0 To 2
        TxtGridValidade(A) = ""
    Next A
    '****************************************************************************************************************************
    '********************************************* MIX **************************************************************************
    '****************************************************************************************************************************
    For A = 0 To 2
        TxtGridMix(A) = ""
    Next A
    '****************************************************************************************************************************
    '********************************************* PROMOCAO *********************************************************************
    '****************************************************************************************************************************
    For A = 0 To 4
        TxtGridPromocao(A) = ""
    Next A
    '****************************************************************************************************************************
    '********************************************* CUSTO ************************************************************************
    '****************************************************************************************************************************
    For A = 0 To 26
        TxtGridCusto(A) = ""
    Next A
    '****************************************************************************************************************************
    '********************************************* PRATICADO ********************************************************************
    '****************************************************************************************************************************
    For A = 0 To 3
        TxtGridPraticado(A) = ""
    Next A
    '****************************************************************************************************************************
    '********************************************* ARMAZENAGEM ******************************************************************
    '****************************************************************************************************************************
    For A = 0 To 3
        TxtGridArmazenagem(A) = ""
    Next A
    '****************************************************************************************************************************
    '********************************************* DEMANDA **********************************************************************
    '****************************************************************************************************************************
    For A = 0 To 19
        TxtGridDemanda(A) = ""
    Next A
    '****************************************************************************************************************************
    '********************************************* CAMPANHA *********************************************************************
    '****************************************************************************************************************************
    For A = 0 To 4
        TxtGridCampanha(A) = ""
    Next A
    '****************************************************************************************************************************
    Botao_Gravar
End Sub
Private Sub PosicionarGrid()
    '****************************************************************************************************************************
    '********************************************* CUSTO ************************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollCusto.Min = 0
    ScrollCusto.Value = 0
    ScrollCusto.Max = 0
    For A = 0 To 26
        TxtGridCusto(A).Alignment = DBGridCusto.Columns(A).Alignment
        TxtGridCusto(A).Top = 0
        TxtGridCusto(A).Left = PosL
        TxtGridCusto(A).Width = DBGridCusto.Columns(A).Width
        ScrollCusto.Max = ScrollCusto.Max + DBGridCusto.Columns(A).Width
        PosL = PosL + DBGridCusto.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraCustoPrincipal.Caption = ""
    FraCustoPrincipal.Left = 90
    FraCustoPrincipal.Top = 120
    FraCusto.Caption = ""
    FraCustoBase.Caption = ""
    FraCustoNavega.Caption = ""
    FraCustoDados.Caption = ""
    FraCustoBase.BorderStyle = 0
    FraCustoNavega.BorderStyle = 0
    FraCustoDados.BorderStyle = 0
    FraCustoBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridCusto.Left = 100
    DBGridCusto.Top = 50
    DBGridCusto.Height = 1420
    DBGridCusto.Width = PosL
    '****************************************************************************************************************************
    FraCusto.Left = 100
    FraCusto.Top = 150
    FraCusto.Height = 2800
    FraCusto.Width = 10300
    '****************************************************************************************************************************
    FraCustoBase.Left = 500
    FraCustoBase.Top = 120
    FraCustoBase.Height = 2100
    FraCustoBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraCustoNavega.Left = 0
    FraCustoNavega.Top = 0
    FraCustoNavega.Height = 1500
    FraCustoNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraCustoDados.Left = 0
    FraCustoDados.Top = 1500
    FraCustoDados.Height = 500
    FraCustoDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraCustoBotao.Left = 1000
    FraCustoBotao.Top = 2300
    FraCustoBotao.Height = 400
    FraCustoBotao.Width = 950
    '****************************************************************************************************************************
    CmdCustoFirst.Left = 100
    CmdCustoFirst.Top = 500
    CmdCustoFirst.Height = 300
    CmdCustoFirst.Width = 300
    '****************************************************************************************************************************
    CmdCustoPrevious.Left = 100
    CmdCustoPrevious.Top = 800
    CmdCustoPrevious.Height = 300
    CmdCustoPrevious.Width = 300
    '****************************************************************************************************************************
    CmdCustoNext.Left = 100
    CmdCustoNext.Top = 1100
    CmdCustoNext.Height = 300
    CmdCustoNext.Width = 300
    '****************************************************************************************************************************
    CmdCustoLast.Left = 100
    CmdCustoLast.Top = 1400
    CmdCustoLast.Height = 300
    CmdCustoLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* PROMOCAO *********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollPromocao.Min = 0
    ScrollPromocao.Value = 0
    ScrollPromocao.Max = 0
    For A = 0 To 6
        TxtGridPromocao(A).Alignment = DBGridPromocao.Columns(A).Alignment
        TxtGridPromocao(A).Top = 0
        TxtGridPromocao(A).Left = PosL
        TxtGridPromocao(A).Width = DBGridPromocao.Columns(A).Width
        ScrollPromocao.Max = ScrollPromocao.Max + DBGridPromocao.Columns(A).Width
        PosL = PosL + DBGridPromocao.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraPromocaoPrincipal.Caption = ""
    FraPromocaoPrincipal.Left = 90
    FraPromocaoPrincipal.Top = 120
    FraPromocao.Caption = ""
    FraPromocaoBase.Caption = ""
    FraPromocaoNavega.Caption = ""
    FraPromocaoDados.Caption = ""
    FraPromocaoBase.BorderStyle = 0
    FraPromocaoNavega.BorderStyle = 0
    FraPromocaoDados.BorderStyle = 0
    FraPromocaoBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridPromocao.Left = 100
    DBGridPromocao.Top = 50
    DBGridPromocao.Height = 1420
    DBGridPromocao.Width = PosL
    '****************************************************************************************************************************
    FraPromocao.Left = 100
    FraPromocao.Top = 150
    FraPromocao.Height = 2800
    FraPromocao.Width = 10300
    '****************************************************************************************************************************
    FraPromocaoBase.Left = 500
    FraPromocaoBase.Top = 120
    FraPromocaoBase.Height = 2100
    FraPromocaoBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraPromocaoNavega.Left = 0
    FraPromocaoNavega.Top = 0
    FraPromocaoNavega.Height = 1500
    FraPromocaoNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraPromocaoDados.Left = 0
    FraPromocaoDados.Top = 1500
    FraPromocaoDados.Height = 500
    FraPromocaoDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraPromocaoBotao.Left = 1000
    FraPromocaoBotao.Top = 2300
    FraPromocaoBotao.Height = 400
    FraPromocaoBotao.Width = 1300
    '****************************************************************************************************************************
    CmdPromocaoFirst.Left = 100
    CmdPromocaoFirst.Top = 500
    CmdPromocaoFirst.Height = 300
    CmdPromocaoFirst.Width = 300
    '****************************************************************************************************************************
    CmdPromocaoPrevious.Left = 100
    CmdPromocaoPrevious.Top = 800
    CmdPromocaoPrevious.Height = 300
    CmdPromocaoPrevious.Width = 300
    '****************************************************************************************************************************
    CmdPromocaoNext.Left = 100
    CmdPromocaoNext.Top = 1100
    CmdPromocaoNext.Height = 300
    CmdPromocaoNext.Width = 300
    '****************************************************************************************************************************
    CmdPromocaoLast.Left = 100
    CmdPromocaoLast.Top = 1400
    CmdPromocaoLast.Height = 300
    CmdPromocaoLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* VALIDADE *********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollValidade.Min = 0
    ScrollValidade.Value = 0
    ScrollValidade.Max = 0
    For A = 0 To 2
        TxtGridValidade(A).Alignment = DBGridValidade.Columns(A).Alignment
        TxtGridValidade(A).Top = 0
        TxtGridValidade(A).Left = PosL
        TxtGridValidade(A).Width = DBGridValidade.Columns(A).Width
        ScrollValidade.Max = ScrollValidade.Max + DBGridValidade.Columns(A).Width
        PosL = PosL + DBGridValidade.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraValidadePrincipal.Caption = ""
    FraValidadePrincipal.Left = 90
    FraValidadePrincipal.Top = 120
    FraValidade.Caption = ""
    FraValidadeBase.Caption = ""
    FraValidadeNavega.Caption = ""
    FraValidadeDados.Caption = ""
    FraValidadeBase.BorderStyle = 0
    FraValidadeNavega.BorderStyle = 0
    FraValidadeDados.BorderStyle = 0
    FraValidadeBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridValidade.Left = 100
    DBGridValidade.Top = 50
    DBGridValidade.Height = 1420
    DBGridValidade.Width = PosL
    '****************************************************************************************************************************
    FraValidade.Left = 100
    FraValidade.Top = 150
    FraValidade.Height = 2800
    FraValidade.Width = 10300
    '****************************************************************************************************************************
    FraValidadeBase.Left = 500
    FraValidadeBase.Top = 120
    FraValidadeBase.Height = 2100
    FraValidadeBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraValidadeNavega.Left = 0
    FraValidadeNavega.Top = 0
    FraValidadeNavega.Height = 1500
    FraValidadeNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraValidadeDados.Left = 0
    FraValidadeDados.Top = 1500
    FraValidadeDados.Height = 500
    FraValidadeDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraValidadeBotao.Left = 1000
    FraValidadeBotao.Top = 2300
    FraValidadeBotao.Height = 400
    FraValidadeBotao.Width = 950
    '****************************************************************************************************************************
    CmdValidadeFirst.Left = 100
    CmdValidadeFirst.Top = 500
    CmdValidadeFirst.Height = 300
    CmdValidadeFirst.Width = 300
    '****************************************************************************************************************************
    CmdValidadePrevious.Left = 100
    CmdValidadePrevious.Top = 800
    CmdValidadePrevious.Height = 300
    CmdValidadePrevious.Width = 300
    '****************************************************************************************************************************
    CmdValidadeNext.Left = 100
    CmdValidadeNext.Top = 1100
    CmdValidadeNext.Height = 300
    CmdValidadeNext.Width = 300
    '****************************************************************************************************************************
    CmdValidadeLast.Left = 100
    CmdValidadeLast.Top = 1400
    CmdValidadeLast.Height = 300
    CmdValidadeLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* MIX **************************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollMix.Min = 0
    ScrollMix.Value = 0
    ScrollMix.Max = 0
    For A = 0 To 2
        TxtGridMix(A).Alignment = DBGridMix.Columns(A).Alignment
        TxtGridMix(A).Top = 0
        TxtGridMix(A).Left = PosL
        TxtGridMix(A).Width = DBGridMix.Columns(A).Width
        ScrollMix.Max = ScrollMix.Max + DBGridMix.Columns(A).Width
        PosL = PosL + DBGridMix.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraMixPrincipal.Caption = ""
    FraMixPrincipal.Left = 90
    FraMixPrincipal.Top = 120
    FraMix.Caption = ""
    FraMixBase.Caption = ""
    FraMixNavega.Caption = ""
    FraMixDados.Caption = ""
    FraMixBase.BorderStyle = 0
    FraMixNavega.BorderStyle = 0
    FraMixDados.BorderStyle = 0
    FraMixBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridMix.Left = 100
    DBGridMix.Top = 50
    DBGridMix.Height = 1420
    DBGridMix.Width = PosL
    '****************************************************************************************************************************
    FraMix.Left = 100
    FraMix.Top = 150
    FraMix.Height = 2800
    FraMix.Width = 10300
    '****************************************************************************************************************************
    FraMixBase.Left = 500
    FraMixBase.Top = 120
    FraMixBase.Height = 2100
    FraMixBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraMixNavega.Left = 0
    FraMixNavega.Top = 0
    FraMixNavega.Height = 1500
    FraMixNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraMixDados.Left = 0
    FraMixDados.Top = 1500
    FraMixDados.Height = 500
    FraMixDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraMixBotao.Left = 1000
    FraMixBotao.Top = 2300
    FraMixBotao.Height = 400
    FraMixBotao.Width = 950
    '****************************************************************************************************************************
    CmdMixFirst.Left = 100
    CmdMixFirst.Top = 500
    CmdMixFirst.Height = 300
    CmdMixFirst.Width = 300
    '****************************************************************************************************************************
    CmdMixPrevious.Left = 100
    CmdMixPrevious.Top = 800
    CmdMixPrevious.Height = 300
    CmdMixPrevious.Width = 300
    '****************************************************************************************************************************
    CmdMixNext.Left = 100
    CmdMixNext.Top = 1100
    CmdMixNext.Height = 300
    CmdMixNext.Width = 300
    '****************************************************************************************************************************
    CmdMixLast.Left = 100
    CmdMixLast.Top = 1400
    CmdMixLast.Height = 300
    CmdMixLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* PRATICADO ********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollPraticado.Min = 0
    ScrollPraticado.Value = 0
    ScrollPraticado.Max = 0
    For A = 0 To 3
        TxtGridPraticado(A).Alignment = DBGridPraticado.Columns(A).Alignment
        TxtGridPraticado(A).Top = 0
        TxtGridPraticado(A).Left = PosL
        TxtGridPraticado(A).Width = DBGridPraticado.Columns(A).Width
        ScrollPraticado.Max = ScrollPraticado.Max + DBGridPraticado.Columns(A).Width
        PosL = PosL + DBGridPraticado.Columns(A).Width
    Next A
    PosL = PosL + DBGridPraticado.Columns(A).Width
    '****************************************************************************************************************************
    FraPraticadoPrincipal.Caption = ""
    FraPraticadoPrincipal.Left = 90
    FraPraticadoPrincipal.Top = 120
    FraPraticado.Caption = ""
    FraPraticadoBase.Caption = ""
    FraPraticadoNavega.Caption = ""
    FraPraticadoDados.Caption = ""
    FraPraticadoBase.BorderStyle = 0
    FraPraticadoNavega.BorderStyle = 0
    FraPraticadoDados.BorderStyle = 0
    FraPraticadoBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridPraticado.Left = 100
    DBGridPraticado.Top = 50
    DBGridPraticado.Height = 1420
    DBGridPraticado.Width = PosL
    '****************************************************************************************************************************
    FraPraticado.Left = 100
    FraPraticado.Top = 150
    FraPraticado.Height = 2800
    FraPraticado.Width = 10300
    '****************************************************************************************************************************
    FraPraticadoBase.Left = 500
    FraPraticadoBase.Top = 120
    FraPraticadoBase.Height = 2100
    FraPraticadoBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraPraticadoNavega.Left = 0
    FraPraticadoNavega.Top = 0
    FraPraticadoNavega.Height = 1500
    FraPraticadoNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraPraticadoDados.Left = 0
    FraPraticadoDados.Top = 1500
    FraPraticadoDados.Height = 500
    FraPraticadoDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraPraticadoBotao.Left = 1000
    FraPraticadoBotao.Top = 2300
    FraPraticadoBotao.Height = 400
    FraPraticadoBotao.Width = 950
    '****************************************************************************************************************************
    CmdPraticadoFirst.Left = 100
    CmdPraticadoFirst.Top = 500
    CmdPraticadoFirst.Height = 300
    CmdPraticadoFirst.Width = 300
    '****************************************************************************************************************************
    CmdPraticadoPrevious.Left = 100
    CmdPraticadoPrevious.Top = 800
    CmdPraticadoPrevious.Height = 300
    CmdPraticadoPrevious.Width = 300
    '****************************************************************************************************************************
    CmdPraticadoNext.Left = 100
    CmdPraticadoNext.Top = 1100
    CmdPraticadoNext.Height = 300
    CmdPraticadoNext.Width = 300
    '****************************************************************************************************************************
    CmdPraticadoLast.Left = 100
    CmdPraticadoLast.Top = 1400
    CmdPraticadoLast.Height = 300
    CmdPraticadoLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* ARMAZENAGEM ******************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollArmazenagem.Min = 0
    ScrollArmazenagem.Value = 0
    ScrollArmazenagem.Max = 0
    For A = 0 To 3
        TxtGridArmazenagem(A).Alignment = DBGridArmazenagem.Columns(A).Alignment
        TxtGridArmazenagem(A).Top = 0
        TxtGridArmazenagem(A).Left = PosL
        TxtGridArmazenagem(A).Width = DBGridArmazenagem.Columns(A).Width
        ScrollArmazenagem.Max = ScrollArmazenagem.Max + DBGridArmazenagem.Columns(A).Width
        PosL = PosL + DBGridArmazenagem.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraArmazenagemPrincipal.Caption = ""
    FraArmazenagemPrincipal.Left = 90
    FraArmazenagemPrincipal.Top = 120
    FraArmazenagem.Caption = ""
    FraArmazenagemBase.Caption = ""
    FraArmazenagemNavega.Caption = ""
    FraArmazenagemDados.Caption = ""
    FraArmazenagemBase.BorderStyle = 0
    FraArmazenagemNavega.BorderStyle = 0
    FraArmazenagemDados.BorderStyle = 0
    FraArmazenagemBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridArmazenagem.Left = 100
    DBGridArmazenagem.Top = 50
    DBGridArmazenagem.Height = 1420
    DBGridArmazenagem.Width = PosL
    '****************************************************************************************************************************
    FraArmazenagem.Left = 100
    FraArmazenagem.Top = 150
    FraArmazenagem.Height = 2800
    FraArmazenagem.Width = 10300
    '****************************************************************************************************************************
    FraArmazenagemBase.Left = 500
    FraArmazenagemBase.Top = 120
    FraArmazenagemBase.Height = 2100
    FraArmazenagemBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraArmazenagemNavega.Left = 0
    FraArmazenagemNavega.Top = 0
    FraArmazenagemNavega.Height = 1500
    FraArmazenagemNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraArmazenagemDados.Left = 0
    FraArmazenagemDados.Top = 1500
    FraArmazenagemDados.Height = 500
    FraArmazenagemDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraArmazenagemBotao.Left = 1000
    FraArmazenagemBotao.Top = 2300
    FraArmazenagemBotao.Height = 400
    FraArmazenagemBotao.Width = 950
    '****************************************************************************************************************************
    CmdArmazenagemFirst.Left = 100
    CmdArmazenagemFirst.Top = 500
    CmdArmazenagemFirst.Height = 300
    CmdArmazenagemFirst.Width = 300
    '****************************************************************************************************************************
    CmdArmazenagemPrevious.Left = 100
    CmdArmazenagemPrevious.Top = 800
    CmdArmazenagemPrevious.Height = 300
    CmdArmazenagemPrevious.Width = 300
    '****************************************************************************************************************************
    CmdArmazenagemNext.Left = 100
    CmdArmazenagemNext.Top = 1100
    CmdArmazenagemNext.Height = 300
    CmdArmazenagemNext.Width = 300
    '****************************************************************************************************************************
    CmdArmazenagemLast.Left = 100
    CmdArmazenagemLast.Top = 1400
    CmdArmazenagemLast.Height = 300
    CmdArmazenagemLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* CAMPANHA *********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollCampanha.Min = 0
    ScrollCampanha.Value = 0
    ScrollCampanha.Max = 0
    For A = 0 To 4
        TxtGridCampanha(A).Alignment = DBGridCampanha.Columns(A).Alignment
        TxtGridCampanha(A).Top = 0
        TxtGridCampanha(A).Left = PosL
        TxtGridCampanha(A).Width = DBGridCampanha.Columns(A).Width
        ScrollCampanha.Max = ScrollCampanha.Max + DBGridCampanha.Columns(A).Width
        PosL = PosL + DBGridCampanha.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraCampanhaPrincipal.Caption = ""
    FraCampanhaPrincipal.Left = 90
    FraCampanhaPrincipal.Top = 120
    FraCampanha.Caption = ""
    FraCampanhaBase.Caption = ""
    FraCampanhaNavega.Caption = ""
    FraCampanhaDados.Caption = ""
    FraCampanhaBase.BorderStyle = 0
    FraCampanhaNavega.BorderStyle = 0
    FraCampanhaDados.BorderStyle = 0
    FraCampanhaBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridCampanha.Left = 100
    DBGridCampanha.Top = 50
    DBGridCampanha.Height = 1420
    DBGridCampanha.Width = PosL
    '****************************************************************************************************************************
    FraCampanha.Left = 100
    FraCampanha.Top = 150
    FraCampanha.Height = 2800
    FraCampanha.Width = 10300
    '****************************************************************************************************************************
    FraCampanhaBase.Left = 500
    FraCampanhaBase.Top = 120
    FraCampanhaBase.Height = 2100
    FraCampanhaBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraCampanhaNavega.Left = 0
    FraCampanhaNavega.Top = 0
    FraCampanhaNavega.Height = 1500
    FraCampanhaNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraCampanhaDados.Left = 0
    FraCampanhaDados.Top = 1500
    FraCampanhaDados.Height = 500
    FraCampanhaDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraCampanhaBotao.Left = 1000
    FraCampanhaBotao.Top = 2300
    FraCampanhaBotao.Height = 400
    FraCampanhaBotao.Width = 950
    '****************************************************************************************************************************
    CmdCampanhaFirst.Left = 100
    CmdCampanhaFirst.Top = 500
    CmdCampanhaFirst.Height = 300
    CmdCampanhaFirst.Width = 300
    '****************************************************************************************************************************
    CmdCampanhaPrevious.Left = 100
    CmdCampanhaPrevious.Top = 800
    CmdCampanhaPrevious.Height = 300
    CmdCampanhaPrevious.Width = 300
    '****************************************************************************************************************************
    CmdCampanhaNext.Left = 100
    CmdCampanhaNext.Top = 1100
    CmdCampanhaNext.Height = 300
    CmdCampanhaNext.Width = 300
    '****************************************************************************************************************************
    CmdCampanhaLast.Left = 100
    CmdCampanhaLast.Top = 1400
    CmdCampanhaLast.Height = 300
    CmdCampanhaLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* DEMANDA **********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollDemanda.Min = 0
    ScrollDemanda.Value = 0
    ScrollDemanda.Max = 0
    For A = 0 To 19
        TxtGridDemanda(A).Alignment = DBGridDemanda.Columns(A).Alignment
        TxtGridDemanda(A).Top = 0
        TxtGridDemanda(A).Left = PosL
        TxtGridDemanda(A).Width = DBGridDemanda.Columns(A).Width
        ScrollDemanda.Max = ScrollDemanda.Max + DBGridDemanda.Columns(A).Width
        PosL = PosL + DBGridDemanda.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraDemandaPrincipal.Caption = ""
    FraDemandaPrincipal.Left = 90
    FraDemandaPrincipal.Top = 120
    FraDemanda.Caption = ""
    FraDemandaBase.Caption = ""
    FraDemandaNavega.Caption = ""
    FraDemandaDados.Caption = ""
    FraDemandaBase.BorderStyle = 0
    FraDemandaNavega.BorderStyle = 0
    FraDemandaDados.BorderStyle = 0
    FraDemandaBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridDemanda.Left = 100
    DBGridDemanda.Top = 50
    DBGridDemanda.Height = 1420
    DBGridDemanda.Width = PosL
    '****************************************************************************************************************************
    FraDemanda.Left = 100
    FraDemanda.Top = 150
    FraDemanda.Height = 2800
    FraDemanda.Width = 10300
    '****************************************************************************************************************************
    FraDemandaBase.Left = 500
    FraDemandaBase.Top = 120
    FraDemandaBase.Height = 2100
    FraDemandaBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraDemandaNavega.Left = 0
    FraDemandaNavega.Top = 0
    FraDemandaNavega.Height = 1500
    FraDemandaNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraDemandaDados.Left = 0
    FraDemandaDados.Top = 1500
    FraDemandaDados.Height = 500
    FraDemandaDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraDemandaBotao.Left = 1000
    FraDemandaBotao.Top = 2300
    FraDemandaBotao.Height = 400
    FraDemandaBotao.Width = 950
    '****************************************************************************************************************************
    CmdDemandaFirst.Left = 100
    CmdDemandaFirst.Top = 500
    CmdDemandaFirst.Height = 300
    CmdDemandaFirst.Width = 300
    '****************************************************************************************************************************
    CmdDemandaPrevious.Left = 100
    CmdDemandaPrevious.Top = 800
    CmdDemandaPrevious.Height = 300
    CmdDemandaPrevious.Width = 300
    '****************************************************************************************************************************
    CmdDemandaNext.Left = 100
    CmdDemandaNext.Top = 1100
    CmdDemandaNext.Height = 300
    CmdDemandaNext.Width = 300
    '****************************************************************************************************************************
    CmdDemandaLast.Left = 100
    CmdDemandaLast.Top = 1400
    CmdDemandaLast.Height = 300
    CmdDemandaLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* HISTORICO ********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollHistorico.Min = 0
    ScrollHistorico.Value = 0
    ScrollHistorico.Max = 0
    FraTabHistorico.Left = 200
    FraTabHistorico.Top = 400
    TxtGridHistorico(0).Alignment = 2
    'TxtGridHistorico(0).Top = 0
    TxtGridHistorico(0).Left = 3000
    TxtGridHistorico(0).Width = 400
    For A = 0 To 27
        ScrollHistorico.Max = ScrollHistorico.Max + DBGridHistorico.Columns(A).Width
        PosL = PosL + DBGridHistorico.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraHistoricoPrincipal.Caption = ""
    FraHistoricoPrincipal.Left = 90
    FraHistoricoPrincipal.Top = 120
    FraHistorico.Caption = ""
    FraHistoricoBase.Caption = ""
    FraHistoricoNavega.Caption = ""
    FraHistoricoDados.Caption = ""
    FraHistoricoBase.BorderStyle = 0
    FraHistoricoNavega.BorderStyle = 0
    FraHistoricoDados.BorderStyle = 0
    FraHistoricoBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridHistorico.Left = 100
    DBGridHistorico.Top = 50
    DBGridHistorico.Height = 1420
    DBGridHistorico.Width = PosL
    '****************************************************************************************************************************
    FraHistorico.Left = 100
    FraHistorico.Top = 150
    FraHistorico.Height = 2800
    FraHistorico.Width = 10300
    '****************************************************************************************************************************
    FraHistoricoBase.Left = 500
    FraHistoricoBase.Top = 120
    FraHistoricoBase.Height = 2100
    FraHistoricoBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraHistoricoNavega.Left = 0
    FraHistoricoNavega.Top = 0
    FraHistoricoNavega.Height = 1500
    FraHistoricoNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraHistoricoDados.Left = 0
    FraHistoricoDados.Top = 1500
    FraHistoricoDados.Height = 500
    FraHistoricoDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraHistoricoBotao.Left = 1000
    FraHistoricoBotao.Top = 2300
    FraHistoricoBotao.Height = 400
    FraHistoricoBotao.Width = 950
    '****************************************************************************************************************************
    CmdHistoricoFirst.Left = 100
    CmdHistoricoFirst.Top = 500
    CmdHistoricoFirst.Height = 300
    CmdHistoricoFirst.Width = 300
    '****************************************************************************************************************************
    CmdHistoricoPrevious.Left = 100
    CmdHistoricoPrevious.Top = 800
    CmdHistoricoPrevious.Height = 300
    CmdHistoricoPrevious.Width = 300
    '****************************************************************************************************************************
    CmdHistoricoNext.Left = 100
    CmdHistoricoNext.Top = 1100
    CmdHistoricoNext.Height = 300
    CmdHistoricoNext.Width = 300
    '****************************************************************************************************************************
    CmdHistoricoLast.Left = 100
    CmdHistoricoLast.Top = 1400
    CmdHistoricoLast.Height = 300
    CmdHistoricoLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* IGUALADOR DE EMPRESAS ********************************************************
    '****************************************************************************************************************************
    CmdValidade(2).Visible = True
    CmdMix(2).Visible = True
    CmdPromocao(1).Visible = True
    CmdPromocao(2).Visible = True
    CmdCusto(2).Visible = True
    CmdPraticado(2).Visible = True
    CmdCampanha(2).Visible = True
    '****************************************************************************************************************************
    CmdArmazenagem(2).Visible = True
    CmdDemanda(2).Visible = False
    '****************************************************************************************************************************
    If Val(EmpresaFixa) <> 0 Then
        CmdValidade(2).Visible = False
        CmdMix(2).Visible = False
        CmdPromocao(1).Visible = False
        CmdPromocao(2).Visible = False
        CmdCusto(2).Visible = False
        CmdPraticado(2).Visible = False
        CmdCampanha(2).Visible = False
    End If
    '****************************************************************************************************************************
    ListaCusto.Clear
    For A = 0 To 26
        ListaCusto.AddItem (DBGridCusto.Columns(A).Caption)
    Next A
    For A = 0 To 26
        ListaCusto.Selected(A) = True
    Next A
    '****************************************************************************************************************************
    If Left(ServicoOracle, 5) = "BALAU" Then
        ListaCusto.Selected(1) = False
        ListaCusto.Selected(2) = False
        ListaCusto.Selected(6) = False
        ListaCusto.Selected(10) = False
        ListaCusto.Selected(11) = False
        ListaCusto.Selected(12) = False
        ListaCusto.Selected(13) = False
        ListaCusto.Selected(14) = False
        ListaCusto.Selected(15) = False
        ListaCusto.Selected(16) = False
        ListaCusto.Selected(18) = False
        ListaCusto.Selected(19) = False
        ListaCusto.Selected(20) = False
        ListaCusto.Selected(21) = False
        ListaCusto.Selected(22) = False
        ListaCusto.Selected(25) = False
    End If
    '****************************************************************************************************************************
    PosL = 400
    ScrollCusto.Min = 0
    ScrollCusto.Value = 0
    ScrollCusto.Max = 0
    For A = 0 To ListaCusto.ListCount - 1
        If ListaCusto.Selected(A) = True Then
            TxtGridCusto(A).Left = PosL
            ScrollCusto.Max = ScrollCusto.Max + DBGridCusto.Columns(A).Width
            PosL = PosL + DBGridCusto.Columns(A).Width
        Else
            DBGridCusto.Columns(A).Visible = False
            TxtGridCusto(A).Visible = False
        End If
    Next A
    '****************************************************************************************************************************
    ScrollCusto.Left = 1700
    ScrollCusto.Top = 1850
    ListaCusto.Left = 2200
    ListaCusto.Top = 2300
    ListaCusto.ListIndex = 0
End Sub
Private Sub ListaCusto_ItemCheck(Item As Integer)
    If TxtCodigo = "" Then Exit Sub
    ListaCusto.Selected(0) = True
    ListaCusto.Selected(3) = True
    ListaCusto.Selected(23) = True
    For A = 0 To ListaCusto.ListCount - 1
        If ListaCusto.Selected(A) = True Then
            DBGridCusto.Columns(A).Visible = True
            TxtGridCusto(A).Visible = True
        Else
            DBGridCusto.Columns(A).Visible = False
            TxtGridCusto(A).Visible = False
        End If
    Next A
    '****************************************************************************************************************************
    PosL = 400
    ScrollCusto.Min = 0
    ScrollCusto.Value = 0
    ScrollCusto.Max = 0
    For A = 0 To ListaCusto.ListCount - 1
        If ListaCusto.Selected(A) = True Then
            TxtGridCusto(A).Left = PosL
            ScrollCusto.Max = ScrollCusto.Max + DBGridCusto.Columns(A).Width
            PosL = PosL + DBGridCusto.Columns(A).Width
        End If
    Next A
    '****************************************************************************************************************************
    DisplayCusto
End Sub
Private Sub ScrollValidade_Change()
    '****************************************************************************************************************************
    '********************************************* VALIDADE *********************************************************************
    '****************************************************************************************************************************
    FraValidadeNavega.Left = -ScrollValidade.Value
    FraValidadeDados.Left = -ScrollValidade.Value
End Sub
Private Sub ScrollMix_Change()
    '****************************************************************************************************************************
    '********************************************* MIX **************************************************************************
    '****************************************************************************************************************************
    FraMixNavega.Left = -ScrollMix.Value
    FraMixDados.Left = -ScrollMix.Value
End Sub
Private Sub ScrollPromocao_Change()
    '****************************************************************************************************************************
    '********************************************* PROMOCAO *********************************************************************
    '****************************************************************************************************************************
    FraPromocaoNavega.Left = -ScrollPromocao.Value
    FraPromocaoDados.Left = -ScrollPromocao.Value
End Sub
Private Sub ScrollPraticado_Change()
    '****************************************************************************************************************************
    '********************************************* PRATICADO ********************************************************************
    '****************************************************************************************************************************
    FraPraticadoNavega.Left = -ScrollPraticado.Value
    FraPraticadoDados.Left = -ScrollPraticado.Value
End Sub
Private Sub ScrollArmazenagem_Change()
    '****************************************************************************************************************************
    '********************************************* ARMAZENAGEM ******************************************************************
    '****************************************************************************************************************************
    FraArmazenagemNavega.Left = -ScrollArmazenagem.Value
    FraArmazenagemDados.Left = -ScrollArmazenagem.Value
End Sub
Private Sub ScrollCampanha_Change()
    '****************************************************************************************************************************
    '********************************************* CAMPANHA *********************************************************************
    '****************************************************************************************************************************
    FraCampanhaNavega.Left = -ScrollCampanha.Value
    FraCampanhaDados.Left = -ScrollCampanha.Value
End Sub
Private Sub ScrollDemanda_Change()
    '****************************************************************************************************************************
    '********************************************* DEMANDA **********************************************************************
    '****************************************************************************************************************************
    FraDemandaNavega.Left = -ScrollDemanda.Value
    FraDemandaDados.Left = -ScrollDemanda.Value
End Sub
Private Sub ScrollCusto_Change()
    '****************************************************************************************************************************
    '********************************************* CUSTO ************************************************************************
    '****************************************************************************************************************************
    FraCustoNavega.Left = -ScrollCusto.Value
    FraCustoDados.Left = -ScrollCusto.Value
End Sub
Private Sub ScrollHistorico_Change()
    '****************************************************************************************************************************
    '********************************************* HISTORICO ********************************************************************
    '****************************************************************************************************************************
    FraHistoricoNavega.Left = -ScrollHistorico.Value
    FraHistoricoDados.Left = -ScrollHistorico.Value
End Sub
'*********************************************************************************************************************************
'************************************************** VALIDADE *********************************************************************
'*********************************************************************************************************************************
Private Sub CmdValidade_GotFocus(Index As Integer)
    ScrollValidade.Value = 0
    FraValidadeNavega.Left = 0
End Sub
Private Sub CmdValidade_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub CmdValidade_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdValidade(Index).SetFocus
End Sub
Private Sub CmdValidade_Click(Index As Integer)
    If TxtGridValidade(0) = "" Then
        TxtGridValidade(0).SetFocus
        Exit Sub
    End If
    If Index = 2 Then
        Msg = MsgBox("Deseja Igualar para para Demais Empresas ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção")
        If Msg = vbNo Then Index = 0
    End If
    Screen.MousePointer = vbHourglass
    If Index = 0 Then
        SQL = "UPDATE CadProdutoValidadeTmp SET" + Chr(13)
        SQL = SQL + "Validade = " + MSqlNum(TxtGridValidade(2)) + Chr(13)
        SQL = SQL + "WHERE Empresa = " + AspTip + TxtGridValidade(0) + AspTip
        If CaminhoCliente = "SAVEG" Then
            If TblWorkEmp("Empresa") = "36" Then
               SQL = SQL + " AND  Empresa = " + MSqlStr("36")
            Else
               SQL = SQL + " AND  Empresa <> " + MSqlStr("36")
            End If
        End If
        AbreTabela.SqlSELECT (SQL)
    End If
    If Index = 2 Then
        SQL = "UPDATE CadProdutoValidadeTmp SET " + Chr(13)
        SQL = SQL + " Validade = " + MSqlNum(TxtGridValidade(2))
        If CaminhoCliente = "SAVEG" Then
            If TblWorkEmp("Empresa") = "36" Then
               SQL = SQL + " AND  Empresa = " + MSqlStr("36")
            Else
               SQL = SQL + " AND  Empresa <> " + MSqlStr("36")
            End If
        End If
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayValidade
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    For A = 0 To 2
        TxtGridValidade(A) = ""
    Next A
    TxtGridValidade(0).SetFocus
End Sub
Private Sub DisplayValidade()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " CadProdutoValidadeTmp.Empresa As " + DBGridValidade.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadEmpresa.Fantasia As " + DBGridValidade.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoValidadeTmp.Validade As " + DBGridValidade.Columns(2).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " CadProdutoValidadeTmp" + " ," + Chr(13)
    SQL = SQL + " CadEmpresa"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " CadProdutoValidadeTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY CadProdutoValidadeTmp.Empresa"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoValidade.Close
    On Error GoTo 0
    TblGridCadProdutoValidade.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridValidade.DataSource = TblGridCadProdutoValidade
    If Not (TblGridCadProdutoValidade.EOF) Then TblGridCadProdutoValidade.MoveFirst
End Sub
Private Sub CmdValidadeFirst_Click()
    If Not (TblGridCadProdutoValidade.EOF) Then TblGridCadProdutoValidade.MoveFirst
    CmdValidadeFirst.SetFocus
End Sub
Private Sub CmdValidadePrevious_Click()
    On Error Resume Next
    If Not TblGridCadProdutoValidade.BOF Then TblGridCadProdutoValidade.MovePrevious
    If DBGridValidade.Row < 0 Then TblGridCadProdutoValidade.MoveFirst
    CmdValidadePrevious.SetFocus
End Sub
Private Sub CmdValidadeNext_Click()
    If Not TblGridCadProdutoValidade.EOF Then TblGridCadProdutoValidade.MoveNext
    If DBGridValidade.Row < 0 Then TblGridCadProdutoValidade.MoveLast
    CmdValidadeNext.SetFocus
End Sub
Private Sub CmdValidadeLast_Click()
    If Not (TblGridCadProdutoValidade.EOF) Then TblGridCadProdutoValidade.MoveLast
    CmdValidadeLast.SetFocus
End Sub
Private Sub DBGridValidade_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 2
        TxtGridValidade(A) = DBGridValidade.Columns(A)
    Next A
    TxtGridValidade(0).SetFocus
End Sub
Private Sub TxtGridValidade_GotFocus(Index As Integer)
    '****************************************************************************************************************************
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    '****************************************************************************************************************************
    TxtGridValidade(Index).SelStart = 0
    TxtGridValidade(Index).SelLength = Len(TxtGridValidade(Index))
    TxtGridValidade(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridValidade(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollValidade.Value = ScrollPosicao
    FraValidadeNavega.Left = -ScrollValidade.Value
End Sub
Private Sub TxtGridValidade_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridValidade(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridValidade(Index)
            FrmGridCadEmpresa.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridValidade_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridValidade(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 0 Then TxtGridValidade(2).SetFocus: Exit Sub
        If Index = 2 Then
            If TxtGridValidade(1) = "" Then TxtGridValidade(1).SetFocus: Exit Sub
            If TxtGridValidade(2) = "" Then TxtGridValidade(2).SetFocus: Exit Sub
            CmdValidade(2).SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridValidade_LostFocus(Index As Integer)
    Dim Masc(3) As String
    Masc(0) = "##"                      'Empresa
    Masc(1) = ""                        'Fantasia
    Masc(2) = "99999999#"               'Validade
    TxtGridValidade(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridValidade(0) = "" And FocoPoint = False Then
        For A = 0 To 2
            TxtGridValidade(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridValidade(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridValidade(Index): Mascara: TxtGridValidade(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " CadProdutoValidadeTmp.Empresa As " + DBGridValidade.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadEmpresa.Fantasia As " + DBGridValidade.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoValidadeTmp.Validade As " + DBGridValidade.Columns(2).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " CadProdutoValidadeTmp" + " ," + Chr(13)
            SQL = SQL + " CadEmpresa"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " CadProdutoValidadeTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
            SQL = SQL + " AND  CadProdutoValidadeTmp.Empresa = " + AspTip + TxtGridValidade(Index) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 2
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridValidade(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridValidade(A): Mascara: TxtGridValidade(A) = MascRet
                        End If
                    Else
                        TxtGridValidade(A) = ""
                    End If
                Next A
                If Val(EmpresaFixa) <> 0 Then
                    MsgBox "Somente pela Matriz", vbExclamation, "Atenção"
                    For A = 0 To 2
                        TxtGridValidade(A) = ""
                    Next A
                    TxtGridValidade(0).SetFocus
                    Exit Sub
                End If
            Else
                Set TblCons = Nothing
                SQL = " SELECT * FROM CadEmpresa " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Codigo = " + AspTip + TxtGridValidade(Index) + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    MsgBox "Não Cadastrado", vbExclamation, "Atenção"
                    TxtGridValidade(Index).SetFocus
                    Set TblCons = Nothing
                    Exit Sub
                Else
                    TxtGridValidade(Index + 1) = TblCons("Fantasia")
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
End Sub
'*********************************************************************************************************************************
'************************************************** MIX **************************************************************************
'*********************************************************************************************************************************
Private Sub CmdMix_GotFocus(Index As Integer)
    ScrollMix.Value = 0
    FraMixNavega.Left = 0
End Sub
Private Sub CmdMix_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub CmdMix_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdMix(Index).SetFocus
End Sub
Private Sub CmdMix_Click(Index As Integer)
    If TxtGridMix(0) = "" Then
        TxtGridMix(0).SetFocus
        Exit Sub
    End If
    If Index = 2 Then
        Msg = MsgBox("Deseja Igualar para para Demais Empresas ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção")
        If Msg = vbNo Then Index = 0
    End If
    Screen.MousePointer = vbHourglass
    If Index = 0 Then
        SQL = "UPDATE CadProdutoMixTmp SET" + Chr(13)
        SQL = SQL + "Mix = " + AspTip + TxtGridMix(2) + AspTip + Chr(13)
        SQL = SQL + "WHERE " + Chr(13)
        SQL = SQL + "Empresa = " + AspTip + TxtGridMix(0) + AspTip
        If CaminhoCliente = "SAVEG" Then
            If TblWorkEmp("Empresa") = "36" Then
               SQL = SQL + " AND  Codigo = " + MSqlStr("36")
            Else
               SQL = SQL + " AND  Codigo <> " + MSqlStr("36")
            End If
        End If
        AbreTabela.SqlSELECT (SQL)
    End If
    If Index = 2 Then
        SQL = "UPDATE CadProdutoMixTmp SET " + Chr(13)
        SQL = SQL + " Mix = " + AspTip + TxtGridMix(2) + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayMix
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    For A = 0 To 2
        TxtGridMix(A) = ""
    Next A
    TxtGridMix(0).SetFocus
End Sub
Private Sub DisplayMix()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " CadProdutoMixTmp.Empresa As " + DBGridMix.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadEmpresa.Fantasia As " + DBGridMix.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoMixTmp.Mix As " + DBGridMix.Columns(2).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " CadProdutoMixTmp" + " ," + Chr(13)
    SQL = SQL + " CadEmpresa"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " CadProdutoMixTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY CadProdutoMixTmp.Empresa"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoMix.Close
    On Error GoTo 0
    TblGridCadProdutoMix.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridMix.DataSource = TblGridCadProdutoMix
    If Not (TblGridCadProdutoMix.EOF) Then TblGridCadProdutoMix.MoveFirst
End Sub
Private Sub CmdMixFirst_Click()
    If Not (TblGridCadProdutoMix.EOF) Then TblGridCadProdutoMix.MoveFirst
    CmdMixFirst.SetFocus
End Sub
Private Sub CmdMixPrevious_Click()
    On Error Resume Next
    If Not TblGridCadProdutoMix.BOF Then TblGridCadProdutoMix.MovePrevious
    If DBGridMix.Row < 0 Then TblGridCadProdutoMix.MoveFirst
    CmdMixPrevious.SetFocus
End Sub
Private Sub CmdMixNext_Click()
    If Not TblGridCadProdutoMix.EOF Then TblGridCadProdutoMix.MoveNext
    If DBGridMix.Row < 0 Then TblGridCadProdutoMix.MoveLast
    CmdMixNext.SetFocus
End Sub
Private Sub CmdMixLast_Click()
    If Not (TblGridCadProdutoMix.EOF) Then TblGridCadProdutoMix.MoveLast
    CmdMixLast.SetFocus
End Sub
Private Sub DBGridMix_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 2
        TxtGridMix(A) = DBGridMix.Columns(A)
    Next A
    TxtGridMix(0).SetFocus
End Sub
Private Sub TxtGridMix_DblClick(Index As Integer)
    If Index = 2 Then
        If Trim(TxtGridMix(Index)) = "" Then TxtGridMix(Index) = "X": CmdMix(0).SetFocus: Exit Sub
        If TxtGridMix(Index) = "X" Then TxtGridMix(Index) = "": CmdMix(0).SetFocus: Exit Sub
    End If
End Sub
Private Sub TxtGridMix_GotFocus(Index As Integer)
    '****************************************************************************************************************************
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    '****************************************************************************************************************************
    TxtGridMix(Index).SelStart = 0
    TxtGridMix(Index).SelLength = Len(TxtGridMix(Index))
    TxtGridMix(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridMix(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollMix.Value = ScrollPosicao
    FraMixNavega.Left = -ScrollMix.Value
End Sub
Private Sub TxtGridMix_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridMix(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridMix(Index)
            FrmGridCadEmpresa.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridMix_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridMix(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 0 Then TxtGridMix(2).SetFocus: Exit Sub
        If Index = 2 Then
            TxtGridMix(Index) = Trim(TxtGridMix(Index))
            CmdMix(2).SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 2 Then
        If Not (KeyAscii = Asc("X") Or KeyAscii = Asc(" ")) Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridMix_LostFocus(Index As Integer)
    Dim Masc(2) As String
    Masc(0) = "##"                      'Empresa
    Masc(1) = ""                        'Fantasia
    Masc(2) = ""                        'Mix
    TxtGridMix(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridMix(0) = "" And FocoPoint = False Then
        For A = 0 To 2
            TxtGridMix(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridMix(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridMix(Index): Mascara: TxtGridMix(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " CadProdutoMixTmp.Empresa As " + DBGridMix.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadEmpresa.Fantasia As " + DBGridMix.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoMixTmp.Mix As " + DBGridMix.Columns(2).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " CadProdutoMixTmp" + " ," + Chr(13)
            SQL = SQL + " CadEmpresa"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " CadProdutoMixTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
            SQL = SQL + " AND  CadProdutoMixTmp.Empresa = " + AspTip + TxtGridMix(Index) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 2
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridMix(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridMix(A): Mascara: TxtGridMix(A) = MascRet
                        End If
                    Else
                        TxtGridMix(A) = ""
                    End If
                Next A
                If Val(EmpresaFixa) <> 0 Then
                    MsgBox "Somente pela Matriz", vbExclamation, "Atenção"
                    For A = 0 To 2
                        TxtGridMix(A) = ""
                    Next A
                    TxtGridMix(0).SetFocus
                    Exit Sub
                End If
            Else
                Set TblCons = Nothing
                SQL = " SELECT * FROM CadEmpresa " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Codigo = " + AspTip + TxtGridMix(Index) + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    MsgBox "Não Cadastrado", vbExclamation, "Atenção"
                    TxtGridMix(Index).SetFocus
                    Set TblCons = Nothing
                    Exit Sub
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
End Sub
'*********************************************************************************************************************************
'************************************************** PROMOCAO *********************************************************************
'*********************************************************************************************************************************
Private Sub CmdPromocao_GotFocus(Index As Integer)
    ScrollPromocao.Value = 0
    FraPromocaoNavega.Left = 0
End Sub
Private Sub CmdPromocao_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub CmdPromocao_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdPromocao(Index).SetFocus
End Sub
Private Sub CmdPromocao_Click(Index As Integer)
    If MVal(TxtGridPromocao(0)) = 0 Then
        TxtGridPromocao(0).SetFocus
        Exit Sub
    End If
    '************************************************************************************************************************
    If MVal(TxtGridPromocao(4)) = 0 Then
        TxtGridPromocao(4).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************
    If Index = 2 Then
        '************************************************************************************************************************
        Me.Hide
        Msg = MsgBox("                             NÃO IGUALARÁ AO SUB-ITEM " + Chr(13) + Chr(13) + "ASSUMIR O VALOR DESTA PROMOÇÃO APENAS PARA A EMPRESA " + TxtGridPromocao(0) + " ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção")
        Me.Show
        DoEvents
        If Msg = vbYes Then
            '********************************************************************************************************************
            Arquivo.BeginTrans
            '********************************************************************************************************************
            SQL = " DELETE CadProdutoPromocaoTmp " + Chr(13)
            SQL = SQL + " WHERE Codigo  = " + MSqlStr(TxtCodigo) + Chr(13)
            SQL = SQL + " AND   Empresa = " + AspTip + TxtGridPromocao(0) + AspTip + Chr(13)
            SQL = SQL + " AND  (PromocaoInicio = " + MSqlDat(TxtGridPromocao(2)) + Chr(13)
            SQL = SQL + "       OR NVL(Promocao,0) = 0 " + Chr(13)
            SQL = SQL + "       OR PromocaoInicio IS NULL" + Chr(13)
            SQL = SQL + "      )"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " INSERT INTO  CadProdutoPromocaoTmp (" + Chr(13)
            SQL = SQL + "Codigo " + ", " + Chr(13)
            SQL = SQL + "Empresa " + ", " + Chr(13)
            SQL = SQL + "PromocaoInicio " + ", " + Chr(13)
            SQL = SQL + "PromocaoFinal " + ", " + Chr(13)
            SQL = SQL + "Promocao " + ", " + Chr(13)
            SQL = SQL + "Usuario " + ", " + Chr(13)
            SQL = SQL + "Ocorrencia " + ") " + Chr(13)
            SQL = SQL + "VALUES " + "(" + Chr(13)
            SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
            SQL = SQL + AspTip + TxtGridPromocao(0) + AspTip + ", " + Chr(13)
            SQL = SQL + MSqlDat(TxtGridPromocao(2)) + ", " + Chr(13)
            SQL = SQL + MSqlDat(TxtGridPromocao(3)) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtGridPromocao(4)) + " , " + Chr(13)
            SQL = SQL + MSqlStr(UsuarioOracle) + " , " + Chr(13)
            SQL = SQL + AspTip + "AJUSTADO PROMOÇÃO INDIVIDUAL" + AspTip + ")  "
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " DELETE CadProdutoPromocao " + Chr(13)
            SQL = SQL + " WHERE Codigo  = " + MSqlStr(TxtCodigo) + Chr(13)
            SQL = SQL + " AND   Empresa = " + AspTip + TxtGridPromocao(0) + AspTip + Chr(13)
            SQL = SQL + " AND  (PromocaoInicio = " + MSqlDat(TxtGridPromocao(2)) + Chr(13)
            SQL = SQL + "       OR NVL(Promocao,0) = 0 " + Chr(13)
            SQL = SQL + "       OR PromocaoInicio IS NULL" + Chr(13)
            SQL = SQL + "      )"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " INSERT INTO  CadProdutoPromocao (" + Chr(13)
            SQL = SQL + "Codigo " + ", " + Chr(13)
            SQL = SQL + "Empresa " + ", " + Chr(13)
            SQL = SQL + "PromocaoInicio " + ", " + Chr(13)
            SQL = SQL + "PromocaoFinal " + ", " + Chr(13)
            SQL = SQL + "Promocao " + ", " + Chr(13)
            SQL = SQL + "Usuario " + ", " + Chr(13)
            SQL = SQL + "Ocorrencia " + ") " + Chr(13)
            SQL = SQL + "VALUES " + "(" + Chr(13)
            SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
            SQL = SQL + AspTip + TxtGridPromocao(0) + AspTip + ", " + Chr(13)
            SQL = SQL + MSqlDat(TxtGridPromocao(2)) + ", " + Chr(13)
            SQL = SQL + MSqlDat(TxtGridPromocao(3)) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtGridPromocao(4)) + " , " + Chr(13)
            SQL = SQL + MSqlStr(UsuarioOracle) + " , " + Chr(13)
            SQL = SQL + AspTip + "AJUSTADO PROMOÇÃO INDIVIDUAL" + AspTip + ")  "
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            Arquivo.CommitTrans
            '********************************************************************************************************************
            DisplayPromocao
            Screen.MousePointer = 0
            '********************************************************************************************************************
            For A = 0 To 6
                TxtGridPromocao(A) = ""
            Next A
            TxtGridPromocao(0).SetFocus
            '********************************************************************************************************************
        End If
        Exit Sub
    End If
    If Index = 3 Then
        '************************************************************************************************************************
        Me.Hide
        Msg = MsgBox("                             NÃO IGUALARÁ AO SUB-ITEM " + Chr(13) + Chr(13) + "ASSUMIR O VALOR DESTA PROMOÇÃO PARA TODAS AS EMPRESAS ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção")
        Me.Show
        DoEvents
        If Msg = vbYes Then
            '********************************************************************************************************************
            Arquivo.BeginTrans
            '********************************************************************************************************************
            SQL = " DELETE CadProdutoPromocaoTmp " + Chr(13)
            SQL = SQL + " WHERE Codigo  = " + MSqlStr(TxtCodigo) + Chr(13)
            SQL = SQL + " AND  (PromocaoInicio = " + MSqlDat(TxtGridPromocao(2)) + Chr(13)
            SQL = SQL + "        OR NVL(Promocao,0) = 0 " + Chr(13)
            SQL = SQL + "        OR PromocaoInicio IS NULL" + Chr(13)
            SQL = SQL + "       )"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " DELETE CadProdutoPromocao " + Chr(13)
            SQL = SQL + " WHERE Codigo  = " + MSqlStr(TxtCodigo) + Chr(13)
            SQL = SQL + " AND  (PromocaoInicio = " + MSqlDat(TxtGridPromocao(2)) + Chr(13)
            SQL = SQL + "       OR NVL(Promocao,0) = 0 " + Chr(13)
            SQL = SQL + "       OR PromocaoInicio IS NULL" + Chr(13)
            SQL = SQL + "       )"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " SELECT Codigo FROM CadEmpresa " + Chr(13)
            SQL = SQL + " WHERE Codigo BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("45")
            If CaminhoCliente = "SAVEG" Then
                If TblWorkEmp("Empresa") = "36" Then
                   SQL = SQL + " AND  Codigo = " + MSqlStr("36")
                Else
                   SQL = SQL + " AND  Codigo <> " + MSqlStr("36")
                End If
            End If
            Set TblConsEmp = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsEmp.EOF) Then
                TblConsEmp.MoveFirst
                While Not (TblConsEmp.EOF)
                    SQL = " INSERT INTO  CadProdutoPromocaoTmp (" + Chr(13)
                    SQL = SQL + "Codigo " + ", " + Chr(13)
                    SQL = SQL + "Empresa " + ", " + Chr(13)
                    SQL = SQL + "PromocaoInicio " + ", " + Chr(13)
                    SQL = SQL + "PromocaoFinal " + ", " + Chr(13)
                    SQL = SQL + "Promocao " + ", " + Chr(13)
                    SQL = SQL + "Usuario " + ", " + Chr(13)
                    SQL = SQL + "Ocorrencia " + ") " + Chr(13)
                    SQL = SQL + "VALUES " + "(" + Chr(13)
                    SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
                    SQL = SQL + MSqlStr(TblConsEmp("Codigo")) + ", " + Chr(13)
                    SQL = SQL + MSqlDat(TxtGridPromocao(2)) + ", " + Chr(13)
                    SQL = SQL + MSqlDat(TxtGridPromocao(3)) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(TxtGridPromocao(4)) + " , " + Chr(13)
                    SQL = SQL + MSqlStr(UsuarioOracle) + " , " + Chr(13)
                    SQL = SQL + AspTip + "AJUSTADO PROMOÇÃO INDIVIDUAL" + AspTip + ")  "
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SQL = " INSERT INTO  CadProdutoPromocao (" + Chr(13)
                    SQL = SQL + "Codigo " + ", " + Chr(13)
                    SQL = SQL + "Empresa " + ", " + Chr(13)
                    SQL = SQL + "PromocaoInicio " + ", " + Chr(13)
                    SQL = SQL + "PromocaoFinal " + ", " + Chr(13)
                    SQL = SQL + "Promocao " + ", " + Chr(13)
                    SQL = SQL + "Usuario " + ", " + Chr(13)
                    SQL = SQL + "Ocorrencia " + ") " + Chr(13)
                    SQL = SQL + "VALUES " + "(" + Chr(13)
                    SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
                    SQL = SQL + MSqlStr(TblConsEmp("Codigo")) + ", " + Chr(13)
                    SQL = SQL + MSqlDat(TxtGridPromocao(2)) + ", " + Chr(13)
                    SQL = SQL + MSqlDat(TxtGridPromocao(3)) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(TxtGridPromocao(4)) + " , " + Chr(13)
                    SQL = SQL + MSqlStr(UsuarioOracle) + " , " + Chr(13)
                    SQL = SQL + AspTip + "AJUSTADO PROMOÇÃO INDIVIDUAL" + AspTip + ")  "
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    TblConsEmp.MoveNext
                Wend
                Set TblConsEmp = Nothing
                '****************************************************************************************************************
                Arquivo.CommitTrans
                '****************************************************************************************************************
                DisplayPromocao
                Screen.MousePointer = 0
                '****************************************************************************************************************
                For A = 0 To 6
                    TxtGridPromocao(A) = ""
                Next A
                TxtGridPromocao(0).SetFocus
                '****************************************************************************************************************
            End If
            Exit Sub
        End If
    End If
    '************************************************************************************************************************
    If TxtGridPromocao(0) = "" Then
        TxtGridPromocao(0).SetFocus
        Exit Sub
    End If
    If CDate(TxtGridPromocao(2)) > CDate(TxtGridPromocao(3)) Then
        TxtGridPromocao(2).SetFocus
        Exit Sub
    End If
    '************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '************************************************************************************************************************
    EmpDup = False
    If Index = 1 Then
      Me.Hide
      Msg = MsgBox("Deseja Igualar para para Demais Empresas ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção")
      Me.Show
      DoEvents
      '********************************************************************************************************************
      If Msg = vbYes Then EmpDup = True
    End If
    '************************************************************************************************************************
    Arquivo.BeginTrans
    '************************************************************************************************************************
    SQL = " DROP TABLE " + UsuarioOracle + ".Filtro"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".Filtro AS " + Mid(Trim(Vinculo_Codigo(TxtCodigo, "CadProduto")), 3)
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    SQL = " CREATE INDEX Codigo ON " + UsuarioOracle + ".Filtro (Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    SQL = " SELECT Codigo FROM CadEmpresa " + Chr(13)
    If EmpDup = True Then
        SQL = SQL + " WHERE Codigo BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("45")
    Else
        SQL = SQL + " WHERE  Codigo = " + AspTip + TxtGridPromocao(0) + AspTip
    End If
    If CaminhoCliente = "SAVEG" Then
        If TblWorkEmp("Empresa") = "36" Then
           SQL = SQL + " AND  Codigo = " + MSqlStr("36")
        Else
           SQL = SQL + " AND  Codigo <> " + MSqlStr("36")
        End If
    End If
    Set TblConsEmp = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsEmp.EOF) Then
        TblConsEmp.MoveFirst
        While Not (TblConsEmp.EOF)
            '************************************************************************************************************************
            SQL = " DELETE CadProdutoPromocaoTmp " + Chr(13)
            SQL = SQL + " WHERE Empresa  = " + MSqlStr(TblConsEmp("Codigo"))
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " INSERT INTO  CadProdutoPromocaoTmp (" + Chr(13)
            SQL = SQL + " Codigo " + ", " + Chr(13)
            SQL = SQL + " Empresa " + ", " + Chr(13)
            SQL = SQL + " PromocaoInicio " + ", " + Chr(13)
            SQL = SQL + " PromocaoFinal " + ", " + Chr(13)
            SQL = SQL + " Promocao " + ", " + Chr(13)
            SQL = SQL + " Usuario " + ", " + Chr(13)
            SQL = SQL + " Ocorrencia " + ") " + Chr(13)
            SQL = SQL + " VALUES " + "(" + Chr(13)
            SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
            SQL = SQL + MSqlStr(TblConsEmp("Codigo")) + ", " + Chr(13)
            SQL = SQL + MSqlDat(TxtGridPromocao(2)) + ", " + Chr(13)
            SQL = SQL + MSqlDat(TxtGridPromocao(3)) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtGridPromocao(4)) + " , " + Chr(13)
            SQL = SQL + MSqlStr(UsuarioOracle) + " , " + Chr(13)
            SQL = SQL + AspTip + "AJUSTADO PROMOÇÃO INDIVIDUAL" + AspTip + ")  "
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " SELECT Codigo FROM " + UsuarioOracle + ".Filtro "
            Set TblConsSubItem = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsSubItem.EOF) Then
                TblConsSubItem.MoveFirst
                While Not (TblConsSubItem.EOF)
                    '************************************************************************************************************************
                    SQL = " DELETE CadProdutoPromocao " + Chr(13) + Chr(13)
                    SQL = SQL + " WHERE Empresa  = " + MSqlStr(TblConsEmp("Codigo")) + Chr(13)
                    SQL = SQL + " AND   Codigo  = " + MSqlStr(TblConsSubItem("Codigo")) + Chr(13)
                    SQL = SQL + " AND   PromocaoInicio  = " + MSqlDat(TxtGridPromocao(2))
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************************
                    SQL = " INSERT INTO  CadProdutoPromocao (" + Chr(13)
                    SQL = SQL + " Codigo " + ", " + Chr(13)
                    SQL = SQL + " Empresa " + ", " + Chr(13)
                    SQL = SQL + " PromocaoInicio " + ", " + Chr(13)
                    SQL = SQL + " PromocaoFinal " + ", " + Chr(13)
                    SQL = SQL + " Promocao " + ", " + Chr(13)
                    SQL = SQL + " Usuario " + ", " + Chr(13)
                    SQL = SQL + " Ocorrencia " + ") " + Chr(13)
                    SQL = SQL + " VALUES " + "(" + Chr(13)
                    SQL = SQL + MSqlStr(TblConsSubItem("Codigo")) + ", " + Chr(13)
                    SQL = SQL + MSqlStr(TblConsEmp("Codigo")) + ", " + Chr(13)
                    SQL = SQL + MSqlDat(TxtGridPromocao(2)) + ", " + Chr(13)
                    SQL = SQL + MSqlDat(TxtGridPromocao(3)) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(TxtGridPromocao(4)) + " , " + Chr(13)
                    SQL = SQL + MSqlStr(UsuarioOracle) + " , " + Chr(13)
                    SQL = SQL + AspTip + "AJUSTADO PROMOÇÃO INDIVIDUAL" + AspTip + ")  "
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************************
                    TblConsSubItem.MoveNext
                Wend
            End If
            Set TblConsSubItem = Nothing
            '************************************************************************************************************************
            TblConsEmp.MoveNext
        Wend
    End If
    Set TblConsEmp = Nothing
    '****************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************
    DisplayPromocao
    Screen.MousePointer = 0
    '************************************************************************************************************************
    For A = 0 To 6
        TxtGridPromocao(A) = ""
    Next A
    TxtGridPromocao(0).SetFocus
End Sub
Private Sub DisplayPromocao()
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " CadProdutoPromocaoTmp.Empresa As " + DBGridPromocao.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadEmpresa.Fantasia As " + DBGridPromocao.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoPromocaoTmp.PromocaoInicio As " + DBGridPromocao.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoPromocaoTmp.PromocaoFinal As " + DBGridPromocao.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoPromocaoTmp.Promocao As " + DBGridPromocao.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoPromocaoTmp.Usuario As " + DBGridPromocao.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoPromocaoTmp.Ocorrencia As " + DBGridPromocao.Columns(6).DataField + "   " + Chr(13)
    SQL = SQL + " FROM CadProdutoPromocaoTmp" + " ," + Chr(13)
    SQL = SQL + " CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE CadProdutoPromocaoTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY CadProdutoPromocaoTmp.Empresa , CadProdutoPromocaoTmp.PromocaoInicio"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoPromocao.Close
    On Error GoTo 0
    TblGridCadProdutoPromocao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridPromocao.DataSource = TblGridCadProdutoPromocao
    If Not (TblGridCadProdutoPromocao.EOF) Then TblGridCadProdutoPromocao.MoveFirst
End Sub
Private Sub CmdPromocaoFirst_Click()
    If Not (TblGridCadProdutoPromocao.EOF) Then TblGridCadProdutoPromocao.MoveFirst
    CmdPromocaoFirst.SetFocus
End Sub
Private Sub CmdPromocaoPrevious_Click()
    On Error Resume Next
    If Not TblGridCadProdutoPromocao.BOF Then TblGridCadProdutoPromocao.MovePrevious
    If DBGridPromocao.Row < 0 Then TblGridCadProdutoPromocao.MoveFirst
    CmdPromocaoPrevious.SetFocus
End Sub
Private Sub CmdPromocaoNext_Click()
    If Not TblGridCadProdutoPromocao.EOF Then TblGridCadProdutoPromocao.MoveNext
    If DBGridPromocao.Row < 0 Then TblGridCadProdutoPromocao.MoveLast
    CmdPromocaoNext.SetFocus
End Sub
Private Sub CmdPromocaoLast_Click()
    If Not (TblGridCadProdutoPromocao.EOF) Then TblGridCadProdutoPromocao.MoveLast
    CmdPromocaoLast.SetFocus
End Sub
Private Sub DBGridPromocao_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 6
        TxtGridPromocao(A) = DBGridPromocao.Columns(A)
    Next A
    TxtGridPromocao(0).SetFocus
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " PromocaoInicio,PromocaoFinal,Promocao " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " CadProdutoPromocao" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + AspTip + TxtGridPromocao(0) + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Codigo =" + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ( " + Chr(13)
    SQL = SQL + "     ( " + Chr(13)
    SQL = SQL + "      " + MSqlDat(Format(Date, "DD/MM/YYYY")) + ">= PromocaoInicio " + Chr(13)
    SQL = SQL + "       AND " + Chr(13)
    SQL = SQL + "      " + MSqlDat(Format(Date, "DD/MM/YYYY")) + "<= PromocaoFinal " + Chr(13)
    SQL = SQL + "      ) " + Chr(13)
    SQL = SQL + "      OR " + Chr(13)
    SQL = SQL + "      PromocaoInicio >  " + MSqlDat(Format(Date, "DD/MM/YYYY")) + Chr(13)
    SQL = SQL + " ) " + Chr(13)
    SQL = SQL + " GROUP BY PromocaoInicio,PromocaoFinal,Promocao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    ListaPromocaoAtiva.Clear
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = Format(TblCons("PromocaoInicio"), "DD/MM/YYYY") + "     "
            Ms = Ms + Format(TblCons("PromocaoFinal"), "DD/MM/YYYY") + "     "
            Ms = Ms + MFormat(TblCons("Promocao"), "9999#,##") + "     "
            Ms = Ms + MFormat(TblCons("Praticado"), "9999#,##")
            ListaPromocaoAtiva.AddItem (Ms)
            TblCons.MoveNext
        Wend
    Else
        ListaPromocaoAtiva.AddItem ("NÃO EXISTE PROMOÇÃO EM ANDAMENTO OU PROMOÇÃO FUTURA")
        ListaPromocaoAtiva.AddItem ("PARA EMPRESA:" + TxtGridPromocao(0) + " PARA DATA IGUAL OU SUPERIOR A " + (Format(Date, "DD/MM/YYYY")))
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub ListaPromocaoAtiva_DblClick()
    ListaPromocao = ListaPromocaoAtiva.List(ListaPromocaoAtiva.ListIndex)
    '****************************************************************************************************************************
    PromoEmp = TxtGridPromocao(0)
    PromoPro = TxtCodigo
    PromoIni = Mid(ListaPromocao, 1, 10)
    PromoFim = Mid(ListaPromocao, 16, 10)
    '****************************************************************************************************************************
    Me.Hide
    Msg = MsgBox("Deseja Realmente Excluir a Promoção para a empresa " + PromoEmp + " ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção")
    If Msg = vbYes Then
        '************************************************************************************************************************
        Msg = MsgBox("Excluir também se houver para as demais empresas ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção")
        DemaisEmpr = Msg
        Msg = MsgBox("Excluir também se houver para os demais Vínculos ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção")
        Me.Show
        DoEvents
        '************************************************************************************************************************
        DemaisVinc = Msg
        '************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        SQL = " DELETE CadProdutoPromocao" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        If DemaisEmpr = vbNo Then
            SQL = SQL + " Empresa = " + AspTip + PromoEmp + AspTip + Chr(13)
            SQL = SQL + " AND " + Chr(13)
        End If
        If DemaisVinc = vbNo Then
            SQL = SQL + " Codigo =" + MSqlStr(PromoPro) + Chr(13)
        Else
            SQL = SQL + " Codigo " + Vinculo_Codigo(PromoPro, "CadProduto") + Chr(13)
        End If
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " PromocaoInicio = " + MSqlDat(PromoIni) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " PromocaoFinal = " + MSqlDat(PromoFim) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "UPDATE CadProdutoPromocaoTmp SET "
        SQL = SQL + " PromocaoInicio = NULL ,"
        SQL = SQL + " PromocaoFinal = NULL ,"
        SQL = SQL + " Promocao = 0 ,"
        SQL = SQL + " Ocorrencia = " + AspTip + "RET.PROM-" + Format(Date, "DDMMYY") + " " + UsuarioOracle + AspTip
        SQL = SQL + " WHERE " + Chr(13)
        If DemaisEmpr = vbNo Then
            SQL = SQL + " Empresa = " + AspTip + PromoEmp + AspTip + Chr(13)
            SQL = SQL + " AND " + Chr(13)
        End If
        If DemaisVinc = vbNo Then
            SQL = SQL + " Codigo =" + MSqlStr(PromoPro) + Chr(13)
        Else
            SQL = SQL + " Codigo " + Vinculo_Codigo(PromoPro, "CadProduto") + Chr(13)
        End If
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " PromocaoInicio = " + MSqlDat(PromoIni) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " PromocaoFinal = " + MSqlDat(PromoFim) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Screen.MousePointer = 0
        '************************************************************************************************************************
        ListaPromocaoAtiva.Clear
        DisplayPromocao
    End If
    Me.Show
    DoEvents
    For A = 0 To 6
        TxtGridPromocao(A) = ""
    Next A
End Sub
Private Sub TxtGridPromocao_GotFocus(Index As Integer)
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    If Index = 2 Then
        If (TxtGridPromocao(Index) = "" Or MVal(TxtGridPromocao(Index)) = 0) Then
            TxtGridPromocao(Index) = Format(TblWorkEmp("Data") + 1, "DD/MM/YYYY")
        End If
    End If
    If Index = 3 Then
        If (TxtGridPromocao(Index) = "" Or MVal(TxtGridPromocao(Index)) = 0) Then
            TxtGridPromocao(Index) = Format(TblWorkEmp("Data") + 2, "DD/MM/YYYY")
        End If
    End If
    '****************************************************************************************************************************
    TxtGridPromocao(Index).SelStart = 0
    TxtGridPromocao(Index).SelLength = Len(TxtGridPromocao(Index))
    TxtGridPromocao(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridPromocao(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollPromocao.Value = ScrollPosicao
    FraPromocaoNavega.Left = -ScrollPromocao.Value
End Sub
Private Sub TxtGridPromocao_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridPromocao(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridPromocao(Index)
            FrmGridCadEmpresa.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridPromocao_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridPromocao(0) = "" Then
            SQL = " DELETE CadProdutoPromocao WHERE" + Chr(13)
            SQL = SQL + " ROWID IN(" + Chr(13)
            SQL = SQL + "         SELECT  ROWID " + Chr(13)
            SQL = SQL + "         FROM CadProdutoPromocao" + Chr(13)
            SQL = SQL + "         WHERE  ( Codigo,Empresa,PromocaoInicio,PromocaoFinal) IN (" + Chr(13)
            SQL = SQL + "                                                                   SELECT   Codigo,Empresa,PromocaoInicio,PromocaoFinal" + Chr(13)
            SQL = SQL + "                                                                   FROM CadProdutoPromocao" + Chr(13)
            SQL = SQL + "                                                                   WHERE Codigo " + Vinculo_Codigo(TxtCodigo, "CadProduto") + Chr(13)
            SQL = SQL + "                                                                   GROUP BY Codigo,Empresa,PromocaoInicio,PromocaoFinal" + Chr(13)
            SQL = SQL + "                                                                   HAVING COUNT(*) > 1" + Chr(13)
            SQL = SQL + "                                                                  )" + Chr(13)
            SQL = SQL + "         MINUS" + Chr(13)
            SQL = SQL + "         SELECT  Max(ROWID) " + Chr(13)
            SQL = SQL + "         FROM CadProdutoPromocao" + Chr(13)
            SQL = SQL + "         WHERE  ( Codigo,Empresa,PromocaoInicio,PromocaoFinal) IN (" + Chr(13)
            SQL = SQL + "                                                                   SELECT   Codigo,Empresa,PromocaoInicio,PromocaoFinal" + Chr(13)
            SQL = SQL + "                                                                   FROM CadProdutoPromocao" + Chr(13)
            SQL = SQL + "                                                                   WHERE Codigo " + Vinculo_Codigo(TxtCodigo, "CadProduto") + Chr(13)
            SQL = SQL + "                                                                   GROUP BY Codigo,Empresa,PromocaoInicio,PromocaoFinal" + Chr(13)
            SQL = SQL + "                                                                   HAVING COUNT(*) > 1" + Chr(13)
            SQL = SQL + "                                                                   )" + Chr(13)
            SQL = SQL + "         GROUP BY Codigo,Empresa,PromocaoInicio,PromocaoFinal" + Chr(13)
            SQL = SQL + "        )"
          '  AbreTabela.SqlSELECT (SQL)
            Limpa_Campos
            TabNavegacao.Tab = 0
            TxtCodigo.SetFocus
            Exit Sub
        End If
        If Index = 0 Then TxtGridPromocao(2).SetFocus: Exit Sub
        If Index = 4 Then
            If TxtGridPromocao(1) = "" Then TxtGridPromocao(1).SetFocus: Exit Sub
            If TxtGridPromocao(2) = "" Then TxtGridPromocao(2).SetFocus: Exit Sub
            If TxtGridPromocao(3) = "" Then TxtGridPromocao(3).SetFocus: Exit Sub
            If TxtGridPromocao(4) = "" Then TxtGridPromocao(4).SetFocus: Exit Sub
            CmdPromocao(1).SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridPromocao_LostFocus(Index As Integer)
    Dim Masc(6) As String
    Masc(0) = "##"                      'Empresa
    Masc(1) = ""                        'Fantasia
    Masc(2) = "##/##/####"              'PromocaoInicio
    Masc(3) = "##/##/####"              'PromocaoFinal
    Masc(4) = "9999999#,##"             'Promocao
    Masc(5) = ""                        'Usuario
    Masc(6) = ""                        'Ocorrencia
    TxtGridPromocao(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridPromocao(0) = "" And FocoPoint = False Then
        For A = 0 To 6
            TxtGridPromocao(A) = ""
        Next A
        Exit Sub
    End If
    If Index = 2 Or Index = 3 Then
        If (TxtGridPromocao(Index) = "" Or MVal(TxtGridPromocao(Index)) = 0) Then
            TxtGridPromocao(Index) = Format(TblWorkEmp("Data") + 1, "DD/MM/YYYY")
        End If
    End If
    If Index = 2 Or Index = 3 Then
        If TxtGridPromocao(2) <> "" And TxtGridPromocao(3) <> "" Then
            If CDate(MFormat(TxtGridPromocao(3), "##/##/####")) > CDate(MFormat(TxtGridPromocao(2), "##/##/####")) + 30 Then
                MsgBox "Data Final provavelmente invalida !!!", vbExclamation, "Atenção"
                TxtGridPromocao(Index + 1).SelLength = Len(TxtGridPromocao(Index + 1))
                TxtGridPromocao(Index + 1).BackColor = &H80000016
                TxtGridPromocao(Index + 1).SetFocus
            End If
        End If
    End If
    If Len(TxtGridPromocao(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridPromocao(Index): Mascara: TxtGridPromocao(Index) = MascRet
        End If
        If Index = 3 And TxtGridPromocao(2) <> "" And TxtGridPromocao(3) <> "" Then
            DtInv = False
            If DtInv = False And (TxtGridPromocao(2) = "00/00/0000" Or TxtGridPromocao(3) = "00/00/0000") Then DtInv = True
            If DtInv = False Then
                If CDate(TxtGridPromocao(2)) > CDate(TxtGridPromocao(3)) Then DtInv = True
            End If
            If DtInv = True Then
                MsgBox "Datas Invalidas", vbExclamation, "Atenção"
                TxtGridPromocao(3) = ""
                TxtGridPromocao(3).SelStart = 0
                TxtGridPromocao(3).SelLength = Len(TxtGridPromocao(Index))
                TxtGridPromocao(3).BackColor = &H80000016
                TxtGridPromocao(3).SetFocus
                Exit Sub
            End If
        End If
        If Index = 0 Then
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " PromocaoInicio,PromocaoFinal,Promocao " + Chr(13)
            SQL = SQL + " FROM CadProdutoPromocao" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + AspTip + TxtGridPromocao(Index) + AspTip + Chr(13)
            SQL = SQL + " AND   Codigo =" + MSqlStr(TxtCodigo) + Chr(13)
            SQL = SQL + " AND   ( " + Chr(13)
            SQL = SQL + "         ( " + Chr(13)
            SQL = SQL + "           " + MSqlDat(Format(Date, "DD/MM/YYYY")) + ">= PromocaoInicio " + Chr(13)
            SQL = SQL + "               AND " + Chr(13)
            SQL = SQL + "           " + MSqlDat(Format(Date, "DD/MM/YYYY")) + "<= PromocaoFinal " + Chr(13)
            SQL = SQL + "         ) " + Chr(13)
            SQL = SQL + "         OR " + Chr(13)
            SQL = SQL + "         PromocaoInicio >  " + MSqlDat(Format(Date, "DD/MM/YYYY")) + Chr(13)
            SQL = SQL + "       ) " + Chr(13)
            SQL = SQL + " GROUP BY PromocaoInicio,PromocaoFinal,Promocao"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            ListaPromocaoAtiva.Clear
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    Ms = Format(TblCons("PromocaoInicio"), "DD/MM/YYYY") + "     "
                    Ms = Ms + Format(TblCons("PromocaoFinal"), "DD/MM/YYYY") + "     "
                    Ms = Ms + MFormat(TblCons("Promocao"), "9999#,##")
                    ListaPromocaoAtiva.AddItem (Ms)
                    TblCons.MoveNext
                Wend
                ListaPromocaoAtiva.ListIndex = 0
            Else
                ListaPromocaoAtiva.AddItem ("NÃO EXISTE PROMOÇÃO EM ANDAMENTO OU PROMOÇÃO FUTURA")
                ListaPromocaoAtiva.AddItem ("PARA EMPRESA:" + TxtGridPromocao(0) + " PARA DATA IGUAL OU SUPERIOR A " + (Format(Date, "DD/MM/YYYY")))
            End If
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " CadProdutoPromocaoTmp.Empresa As " + DBGridPromocao.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadEmpresa.Fantasia As " + DBGridPromocao.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoPromocaoTmp.PromocaoInicio As " + DBGridPromocao.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoPromocaoTmp.PromocaoFinal As " + DBGridPromocao.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoPromocaoTmp.Promocao As " + DBGridPromocao.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoPromocaoTmp.Usuario As " + DBGridPromocao.Columns(5).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoPromocaoTmp.Ocorrencia As " + DBGridPromocao.Columns(6).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " CadProdutoPromocaoTmp" + " ," + Chr(13)
            SQL = SQL + " CadEmpresa"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " CadProdutoPromocaoTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " CadProdutoPromocaoTmp.Empresa = " + AspTip + TxtGridPromocao(Index) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 6
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridPromocao(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridPromocao(A): Mascara: TxtGridPromocao(A) = MascRet
                        End If
                    Else
                        TxtGridPromocao(A) = ""
                    End If
                Next A
                If Val(EmpresaFixa) <> 0 Then
                    MsgBox "Somente pela Matriz", vbExclamation, "Atenção"
                    For A = 0 To 6
                        TxtGridPromocao(A) = ""
                    Next A
                    TxtGridPromocao(0).SetFocus
                    Exit Sub
                End If
                Set TblCons = Nothing
            End If
            If Index = 0 Then
                SQL = " SELECT Fantasia FROM CadEmpresa " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Codigo = " + AspTip + TxtGridPromocao(Index) + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    MsgBox "Não Cadastrado", vbExclamation, "Atenção"
                    TxtGridPromocao(Index).SetFocus
                    Set TblCons = Nothing
                    Exit Sub
                Else
                    TxtGridPromocao(Index + 1) = TblCons("Fantasia")
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
End Sub
'*********************************************************************************************************************************
'************************************************** PRATICADO ********************************************************************
'*********************************************************************************************************************************
Private Sub CmdPraticado_GotFocus(Index As Integer)
    ScrollPraticado.Value = 0
    FraPraticadoNavega.Left = 0
End Sub
Private Sub CmdPraticado_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub CmdPraticado_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdPraticado(Index).SetFocus
End Sub
Private Sub CmdPraticado_Click(Index As Integer)
    If TxtGridPraticado(0) = "" Then
        TxtGridPraticado(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadProdutoCustoTmp " + Chr(13)
    SQL = SQL + "WHERE Empresa = " + AspTip + TxtGridPraticado(0) + AspTip + Chr(13)
    SQL = SQL + "AND   Data = " + MSqlDat(TxtGridPraticado(2))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " SELECT * FROM CadProdutoCustoTmp " + Chr(13)
        SQL = SQL + "WHERE Empresa = " + AspTip + TxtGridPraticado(0) + AspTip + Chr(13)
        SQL = SQL + "AND   Data < " + MSqlDat(TxtGridPraticado(2))
        Set TblConsTmp = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        SQL = " INSERT INTO  CadProdutoCustoTmp (" + Chr(13)
        SQL = SQL + "Codigo " + ", " + Chr(13)
        SQL = SQL + "Empresa " + ", " + Chr(13)
        SQL = SQL + "Data " + ", " + Chr(13)
        SQL = SQL + "ReposicaoCx " + ", " + Chr(13)
        SQL = SQL + "ReposicaoUn " + ", " + Chr(13)
        SQL = SQL + "ReducaoCustoBase " + ", " + Chr(13)
        SQL = SQL + "FreteTipo " + ", " + Chr(13)
        SQL = SQL + "Frete " + ", " + Chr(13)
        SQL = SQL + "FreteValor " + ", " + Chr(13)
        SQL = SQL + "Ipi " + ", " + Chr(13)
        SQL = SQL + "IpiValor " + ", " + Chr(13)
        SQL = SQL + "Icms " + ", " + Chr(13)
        SQL = SQL + "IcmsValor " + ", " + Chr(13)
        SQL = SQL + "Desconto " + ", " + Chr(13)
        SQL = SQL + "DescontoValor " + ", " + Chr(13)
        SQL = SQL + "DescontoNf " + ", " + Chr(13)
        SQL = SQL + "DescontoMercadoria " + ", " + Chr(13)
        SQL = SQL + "CustoFinal " + ", " + Chr(13)
        SQL = SQL + "CustoIcms " + ", " + Chr(13)
        SQL = SQL + "CustoPrazo " + ", " + Chr(13)
        SQL = SQL + "CustoVista " + ", " + Chr(13)
        SQL = SQL + "CustoDevolucao " + ", " + Chr(13)
        SQL = SQL + "CustoTransferencia " + ", " + Chr(13)
        SQL = SQL + "Margem " + ", " + Chr(13)
        SQL = SQL + "Venda " + ", " + Chr(13)
        SQL = SQL + "Praticado " + ", " + Chr(13)
        SQL = SQL + "Usuario " + ", " + Chr(13)
        SQL = SQL + "Ocorrencia " + ", " + Chr(13)
        SQL = SQL + "Operacional" + ") " + Chr(13)
        SQL = SQL + "VALUES " + "(" + Chr(13)
        SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
        SQL = SQL + AspTip + TxtGridPraticado(0) + AspTip + ", " + Chr(13)
        SQL = SQL + MSqlDat(TxtGridPraticado(2)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("ReposicaoCx")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("ReposicaoUn")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("ReducaoCustoBase")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(0) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("Frete")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("FreteValor")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("Ipi")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("IpiValor")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("Icms")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("IcmsValor")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("Desconto")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("DescontoValor")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("DescontoNf")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("DescontoMercadoria")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("CustoFinal")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("CustoIcms")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("CustoPrazo")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("CustoVista")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("CustoDevolucao")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("CustoTransferencia")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("Margem")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TblConsTmp("Venda")) + ", " + Chr(13)
        SQL = SQL + MStr(TxtGridPraticado(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(UsuarioOracle) + " , " + Chr(13)
        SQL = SQL + AspTip + "AJUSTADO PRATICADO POR ACERTO" + AspTip + " , " + Chr(13)
        SQL = SQL + MSqlNum(CustoOper(TxtGridPraticado(0))) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Set TblConsTmp = Nothing
    Else
        SQL = "UPDATE CadProdutoCustoTmp SET " + Chr(13)
        SQL = SQL + "Data = " + MSqlDat(TxtGridPraticado(2)) + ", " + Chr(13)
        SQL = SQL + "ReposicaoCx = " + MSqlNum(TblCons("ReposicaoCx")) + ", " + Chr(13)
        SQL = SQL + "ReposicaoUn = " + MSqlNum(TblCons("ReposicaoUn")) + ", " + Chr(13)
        SQL = SQL + "ReducaoCustoBase = " + MSqlNum(TblCons("ReducaoCustoBase")) + ", " + Chr(13)
        SQL = SQL + "FreteTipo = " + MSqlNum(0) + ", " + Chr(13)
        SQL = SQL + "Frete = " + MSqlNum(TblCons("Frete")) + ", " + Chr(13)
        SQL = SQL + "FreteValor = " + MSqlNum(TblCons("FreteValor")) + ", " + Chr(13)
        SQL = SQL + "Ipi = " + MSqlNum(TblCons("Ipi")) + ", " + Chr(13)
        SQL = SQL + "IpiValor = " + MSqlNum(TblCons("IpiValor")) + ", " + Chr(13)
        SQL = SQL + "Icms = " + MSqlNum(TblCons("Icms")) + ", " + Chr(13)
        SQL = SQL + "IcmsValor = " + MSqlNum(TblCons("IcmsValor")) + ", " + Chr(13)
        SQL = SQL + "Desconto = " + MSqlNum(TblCons("Desconto")) + ", " + Chr(13)
        SQL = SQL + "DescontoValor = " + MSqlNum(TblCons("DescontoValor")) + ", " + Chr(13)
        SQL = SQL + "DescontoNf = " + MSqlNum(TblCons("DescontoNf")) + ", " + Chr(13)
        SQL = SQL + "DescontoMercadoria = " + MSqlNum(TblCons("DescontoMercadoria")) + ", " + Chr(13)
        SQL = SQL + "CustoFinal = " + MSqlNum(TblCons("CustoFinal")) + ", " + Chr(13)
        SQL = SQL + "CustoIcms = " + MSqlNum(TblCons("CustoIcms")) + ", " + Chr(13)
        SQL = SQL + "CustoPrazo = " + MSqlNum(TblCons("CustoPrazo")) + ", " + Chr(13)
        SQL = SQL + "CustoVista = " + MSqlNum(TblCons("CustoVista")) + ", " + Chr(13)
        SQL = SQL + "CustoDevolucao = " + MSqlNum(TblCons("CustoDevolucao")) + ", " + Chr(13)
        SQL = SQL + "CustoTransferencia = " + MSqlNum(TblCons("CustoTransferencia")) + ", " + Chr(13)
        SQL = SQL + "Margem = " + MSqlNum(TblCons("Margem")) + ", " + Chr(13)
        SQL = SQL + "Venda = " + MSqlNum(TblCons("Venda")) + " , " + Chr(13)
        SQL = SQL + "Praticado = " + MSqlNum(TxtGridPraticado(3)) + " , " + Chr(13)
        SQL = SQL + "Usuario = " + MSqlStr(UsuarioOracle) + " , " + Chr(13)
        SQL = SQL + "Operacional = " + MSqlNum(CustoOper(TxtGridPraticado(0))) + "   " + Chr(13)
        SQL = SQL + "WHERE " + Chr(13)
        SQL = SQL + "Empresa = " + AspTip + TxtGridPraticado(0) + AspTip
        SQL = SQL + "AND " + Chr(13)
        SQL = SQL + "Data = " + MSqlDat(TxtGridPraticado(2))
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    If Index = 2 Then
        Msg = MsgBox("Deseja Igualar para para Demais Empresas ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção")
        If Msg = vbYes Then
            '********************************************************************************************************************
            Screen.MousePointer = vbHourglass
            '********************************************************************************************************************
            SQL = " SELECT Codigo FROM CadEmpresa"
            SQL = SQL + " WHERE Codigo BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("45")
            SQL = SQL + " AND   Codigo <> " + AspTip + TxtGridPraticado(0) + AspTip
            If CaminhoCliente = "SAVEG" Then
                If TblWorkEmp("Empresa") = "36" Then
                   SQL = SQL + " AND  Codigo = " + MSqlStr("36")
                Else
                   SQL = SQL + " AND  Codigo <> " + MSqlStr("36")
                End If
            End If
            SQL = SQL + " ORDER BY Codigo"
            Set TblConsEmp = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsEmp.EOF) Then
                TblConsEmp.MoveFirst
                While Not (TblConsEmp.EOF)
                    '************************************************************************************************************
                    SQL = " SELECT * FROM CadProdutoCustoTmp " + Chr(13)
                    SQL = SQL + "WHERE " + Chr(13)
                    SQL = SQL + "Empresa = " + MSqlStr(TblConsEmp("Codigo")) + Chr(13)
                    SQL = SQL + "AND " + Chr(13)
                    SQL = SQL + "Data = " + MSqlDat(TxtGridPraticado(2))
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If TblCons.EOF Then
                        Set TblCons = Nothing
                        '********************************************************************************************************
                        SQL = " SELECT * FROM CadProdutoCustoTmp " + Chr(13)
                        SQL = SQL + "WHERE " + Chr(13)
                        SQL = SQL + "Empresa = " + MSqlStr(TblConsEmp("Codigo")) + Chr(13)
                        SQL = SQL + "AND " + Chr(13)
                        SQL = SQL + "Data < " + MSqlDat(TxtGridPraticado(2))
                        Set TblConsTmp = AbreTabela.SqlSELECT(SQL)
                        '********************************************************************************************************
                        SQL = " INSERT INTO  CadProdutoCustoTmp (" + Chr(13)
                        SQL = SQL + "Codigo " + ", " + Chr(13)
                        SQL = SQL + "Empresa " + ", " + Chr(13)
                        SQL = SQL + "Data " + ", " + Chr(13)
                        SQL = SQL + "ReposicaoCx " + ", " + Chr(13)
                        SQL = SQL + "ReposicaoUn " + ", " + Chr(13)
                        SQL = SQL + "ReducaoCustoBase " + ", " + Chr(13)
                        SQL = SQL + "FreteTipo " + ", " + Chr(13)
                        SQL = SQL + "Frete " + ", " + Chr(13)
                        SQL = SQL + "FreteValor " + ", " + Chr(13)
                        SQL = SQL + "Ipi " + ", " + Chr(13)
                        SQL = SQL + "IpiValor " + ", " + Chr(13)
                        SQL = SQL + "Icms " + ", " + Chr(13)
                        SQL = SQL + "IcmsValor " + ", " + Chr(13)
                        SQL = SQL + "Desconto " + ", " + Chr(13)
                        SQL = SQL + "DescontoValor " + ", " + Chr(13)
                        SQL = SQL + "DescontoNf " + ", " + Chr(13)
                        SQL = SQL + "DescontoMercadoria " + ", " + Chr(13)
                        SQL = SQL + "CustoFinal " + ", " + Chr(13)
                        SQL = SQL + "CustoIcms " + ", " + Chr(13)
                        SQL = SQL + "CustoPrazo " + ", " + Chr(13)
                        SQL = SQL + "CustoVista " + ", " + Chr(13)
                        SQL = SQL + "CustoDevolucao " + ", " + Chr(13)
                        SQL = SQL + "CustoTransferencia " + ", " + Chr(13)
                        SQL = SQL + "Margem " + ", " + Chr(13)
                        SQL = SQL + "Venda " + ", " + Chr(13)
                        SQL = SQL + "Praticado " + ", " + Chr(13)
                        SQL = SQL + "Usuario " + ", " + Chr(13)
                        SQL = SQL + "Ocorrencia " + ", " + Chr(13)
                        SQL = SQL + "Operacional" + ") " + Chr(13)
                        SQL = SQL + "VALUES " + "(" + Chr(13)
                        SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
                        SQL = SQL + MSqlStr(TblConsEmp("Codigo")) + ", " + Chr(13)
                        SQL = SQL + MSqlDat(TxtGridPraticado(2)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("ReposicaoCx")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("ReposicaoUn")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("ReducaoCustoBase")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("Frete")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("FreteValor")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("Ipi")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("IpiValor")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("Icms")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("IcmsValor")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("Desconto")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("DescontoValor")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("DescontoNf")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("DescontoMercadoria")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("CustoFinal")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("CustoIcms")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("CustoPrazo")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("CustoVista")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("CustoDevolucao")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("CustoTransferencia")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("Margem")) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TblConsTmp("Venda")) + ", " + Chr(13)
                        SQL = SQL + MStr(TxtGridPraticado(3)) + ", " + Chr(13)
                        SQL = SQL + MSqlStr(UsuarioOracle) + " , " + Chr(13)
                        SQL = SQL + AspTip + "AJUSTADO PRATICADO POR ACERTO" + AspTip + " , " + Chr(13)
                        SQL = SQL + MSqlNum(CustoOper(TblConsEmp("Codigo"))) + ") " + Chr(13)
                        '********************************************************************************************************
                        AbreTabela.SqlSELECT (SQL)
                        Set TblConsTmp = Nothing
                    Else
                        SQL = "UPDATE CadProdutoCustoTmp SET " + Chr(13)
                        SQL = SQL + "Data = " + MSqlDat(TxtGridPraticado(2)) + ", " + Chr(13)
                        SQL = SQL + "ReposicaoCx = " + MSqlNum(TblCons("ReposicaoCx")) + ", " + Chr(13)
                        SQL = SQL + "ReposicaoUn = " + MSqlNum(TblCons("ReposicaoUn")) + ", " + Chr(13)
                        SQL = SQL + "ReducaoCustoBase = " + MSqlNum(TblCons("ReducaoCustoBase")) + ", " + Chr(13)
                        SQL = SQL + "FreteTipo = " + MSqlNum(0) + ", " + Chr(13)
                        SQL = SQL + "Frete = " + MSqlNum(TblCons("Frete")) + ", " + Chr(13)
                        SQL = SQL + "FreteValor = " + MSqlNum(TblCons("FreteValor")) + ", " + Chr(13)
                        SQL = SQL + "Ipi = " + MSqlNum(TblCons("Ipi")) + ", " + Chr(13)
                        SQL = SQL + "IpiValor = " + MSqlNum(TblCons("IpiValor")) + ", " + Chr(13)
                        SQL = SQL + "Icms = " + MSqlNum(TblCons("Icms")) + ", " + Chr(13)
                        SQL = SQL + "IcmsValor = " + MSqlNum(TblCons("IcmsValor")) + ", " + Chr(13)
                        SQL = SQL + "Desconto = " + MSqlNum(TblCons("Desconto")) + ", " + Chr(13)
                        SQL = SQL + "DescontoValor = " + MSqlNum(TblCons("DescontoValor")) + ", " + Chr(13)
                        SQL = SQL + "DescontoNf = " + MSqlNum(TblCons("DescontoNf")) + ", " + Chr(13)
                        SQL = SQL + "DescontoMercadoria = " + MSqlNum(TblCons("DescontoMercadoria")) + ", " + Chr(13)
                        SQL = SQL + "CustoFinal = " + MSqlNum(TblCons("CustoFinal")) + ", " + Chr(13)
                        SQL = SQL + "CustoIcms = " + MSqlNum(TblCons("CustoIcms")) + ", " + Chr(13)
                        SQL = SQL + "CustoPrazo = " + MSqlNum(TblCons("CustoPrazo")) + ", " + Chr(13)
                        SQL = SQL + "CustoVista = " + MSqlNum(TblCons("CustoVista")) + ", " + Chr(13)
                        SQL = SQL + "CustoDevolucao = " + MSqlNum(TblCons("CustoDevolucao")) + ", " + Chr(13)
                        SQL = SQL + "CustoTransferencia = " + MSqlNum(TblCons("CustoTransferencia")) + ", " + Chr(13)
                        SQL = SQL + "Margem = " + MSqlNum(TblCons("Margem")) + ", " + Chr(13)
                        SQL = SQL + "Venda = " + MSqlNum(TblCons("Venda")) + " , " + Chr(13)
                        SQL = SQL + "Praticado = " + MSqlNum(TxtGridPraticado(3)) + " , " + Chr(13)
                        SQL = SQL + "Usuario = " + MSqlStr(UsuarioOracle) + " , " + Chr(13)
                        SQL = SQL + "Operacional = " + MSqlNum(CustoOper(TblConsEmp("Codigo"))) + "   " + Chr(13)
                        SQL = SQL + "WHERE " + Chr(13)
                        SQL = SQL + "Empresa = " + MSqlStr(TblConsEmp("Codigo"))
                        SQL = SQL + "AND " + Chr(13)
                        SQL = SQL + "Data = " + MSqlDat(TxtGridPraticado(2))
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    Set TblCons = Nothing
                    '************************************************************************************************************
                    TblConsEmp.MoveNext
                Wend
            End If
            Set TblConsEmp = Nothing
        End If
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    DisplayPraticado
    DisplayCusto
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    For A = 0 To 3
        TxtGridPraticado(A) = ""
    Next A
    TxtGridPraticado(0).SetFocus
    Exit Sub
End Sub
Private Sub DisplayPraticado()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.Empresa As " + DBGridPraticado.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadEmpresa.Fantasia As " + DBGridPraticado.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.Data As " + DBGridPraticado.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.Praticado As " + DBGridPraticado.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.Praticado * " + MSqlNum(TxtCoefPreco) + " As " + DBGridPraticado.Columns(4).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp" + " ," + Chr(13)
    SQL = SQL + " CadEmpresa"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY CadProdutoCustoTmp.Empresa,Data"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoPraticado.Close
    On Error GoTo 0
    TblGridCadProdutoPraticado.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridPraticado.DataSource = TblGridCadProdutoPraticado
    If Not (TblGridCadProdutoPraticado.EOF) Then TblGridCadProdutoPraticado.MoveFirst
End Sub
Private Sub CmdPraticadoFirst_Click()
    If Not (TblGridCadProdutoPraticado.EOF) Then TblGridCadProdutoPraticado.MoveFirst
    CmdPraticadoFirst.SetFocus
End Sub
Private Sub CmdPraticadoPrevious_Click()
    On Error Resume Next
    If Not TblGridCadProdutoPraticado.BOF Then TblGridCadProdutoPraticado.MovePrevious
    If DBGridPraticado.Row < 0 Then TblGridCadProdutoPraticado.MoveFirst
    CmdPraticadoPrevious.SetFocus
End Sub
Private Sub CmdPraticadoNext_Click()
    If Not TblGridCadProdutoPraticado.EOF Then TblGridCadProdutoPraticado.MoveNext
    If DBGridPraticado.Row < 0 Then TblGridCadProdutoPraticado.MoveLast
    CmdPraticadoNext.SetFocus
End Sub
Private Sub CmdPraticadoLast_Click()
    If Not (TblGridCadProdutoPraticado.EOF) Then TblGridCadProdutoPraticado.MoveLast
    CmdPraticadoLast.SetFocus
End Sub
Private Sub DBGridPraticado_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 3
        TxtGridPraticado(A) = DBGridPraticado.Columns(A)
    Next A
    TxtGridPraticado(0).SetFocus
End Sub
Private Sub TxtGridPraticado_GotFocus(Index As Integer)
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    If Index = 2 Then
        TxtGridPraticado(Index) = Format(CDate(TblWorkEmp("Data")) + 1, "DD/MM/YYYY")
    End If
    '****************************************************************************************************************************
    TxtGridPraticado(Index).SelStart = 0
    TxtGridPraticado(Index).SelLength = Len(TxtGridPraticado(Index))
    TxtGridPraticado(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridPraticado(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollPraticado.Value = ScrollPosicao
    FraPraticadoNavega.Left = -ScrollPraticado.Value
End Sub
Private Sub TxtGridPraticado_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridPraticado(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridPraticado(Index)
            FrmGridCadEmpresa.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridPraticado_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridPraticado(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 0 Then TxtGridPraticado(2).SetFocus: Exit Sub
        If Index = 3 Then
            If TxtGridPraticado(2) = "" Then TxtGridPraticado(2).SetFocus: Exit Sub
            If TxtGridPraticado(3) = "" Then TxtGridPraticado(3).SetFocus: Exit Sub
            If CmdPraticado(2).Visible = True Then CmdPraticado(2).SetFocus: Exit Sub
            CmdPraticado(0).SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridPraticado_LostFocus(Index As Integer)
    Dim Masc(3) As String
    Masc(0) = "##"                      'Empresa
    Masc(1) = ""                        'Fantasia
    Masc(2) = "##/##/####"              'Data
    Masc(3) = "9999999999#.##"          'Praticado
    TxtGridPraticado(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridPraticado(0) = "" And FocoPoint = False Then
        For A = 0 To 3
            TxtGridPraticado(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridPraticado(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridPraticado(Index): Mascara: TxtGridPraticado(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.Empresa As " + DBGridPraticado.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadEmpresa.Fantasia As " + DBGridPraticado.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.Data As " + DBGridPraticado.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.Praticado As " + DBGridPraticado.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.Praticado * " + MSqlNum(TxtCoefPreco) + " As " + DBGridPraticado.Columns(4).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp" + " ," + Chr(13)
            SQL = SQL + " CadEmpresa"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
            SQL = SQL + " AND  CadProdutoCustoTmp.Empresa = " + AspTip + TxtGridPraticado(Index) + AspTip        'Não Excluir Localização do Praticado no Tmp
            SQL = SQL + " ORDER BY Data DESC"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 3
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridPraticado(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridPraticado(A): Mascara: TxtGridPraticado(A) = MascRet
                        End If
                    Else
                        TxtGridPraticado(A) = ""
                    End If
                Next A
                If Val(EmpresaFixa) <> 0 Then
                    If MVal(TxtGridPraticado(0)) <> Val(EmpresaFixa) Then
                        MsgBox "Somente pela Matriz", vbExclamation, "Atenção"
                        For A = 0 To 3
                            TxtGridPraticado(A) = ""
                        Next A
                        TxtGridPraticado(0).SetFocus
                        Exit Sub
                    End If
                End If
            Else
                Set TblCons = Nothing
                SQL = " SELECT * FROM CadEmpresa " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Codigo = " + AspTip + TxtGridPraticado(Index) + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    MsgBox "Não Cadastrado", vbExclamation, "Atenção"
                    TxtGridPraticado(Index).SetFocus
                    Set TblCons = Nothing
                    Exit Sub
                Else
                    TxtGridPraticado(Index + 1) = TblCons("Fantasia")
                End If
            End If
            Set TblCons = Nothing
        End If
        If Index = 3 Then
            TxtGridPraticado(Index) = PrecoArredondado(TxtGridPraticado(Index))
        End If
    End If
End Sub
Private Sub TxtPromocao_GotFocus()
    TxtPromocao.SelStart = 0
    TxtPromocao.SelLength = Len(TxtPromocao)
    TxtPromocao.BackColor = &H80000016
End Sub
Private Sub TxtPromocao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPromocao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: AlterouGelado = True: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPromocao_LostFocus()
    TxtPromocao.BackColor = &H80000005
    If Len(TxtPromocao) <> 0 Then
        MascTip = "999#,##": MascCpo = TxtPromocao: Mascara: TxtPromocao = MascRet
    End If
End Sub
Private Sub TxtCoefPreco_GotFocus()
    TxtCoefPreco.SelStart = 0
    TxtCoefPreco.SelLength = Len(TxtCoefPreco)
    TxtCoefPreco.BackColor = &H80000016
End Sub
Private Sub TxtCoefPreco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCoefPreco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: AlterouGelado = True: DisplayPraticado: CmdOkEfetivar.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCoefPreco_LostFocus()
    TxtCoefPreco.BackColor = &H80000005
    If Len(TxtCoefPreco) <> 0 Then
        MascTip = "999#,#####": MascCpo = TxtCoefPreco: Mascara: TxtCoefPreco = MascRet
    End If
End Sub
'*********************************************************************************************************************************
'************************************************** ARMAZENAGEM ******************************************************************
'*********************************************************************************************************************************
Private Sub CmdArmazenagem_GotFocus(Index As Integer)
    ScrollArmazenagem.Value = 0
    FraArmazenagemNavega.Left = 0
End Sub
Private Sub CmdArmazenagem_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub CmdArmazenagem_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdArmazenagem(Index).SetFocus
End Sub
Private Sub CmdArmazenagem_Click(Index As Integer)
    If TxtGridArmazenagem(0) = "" Then
        TxtGridArmazenagem(0).SetFocus
        Exit Sub
    End If
    If Index = 2 Then
        Msg = MsgBox("Deseja Igualar para para Demais Empresas ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção")
        If Msg = vbNo Then Index = 0
    End If
    Screen.MousePointer = vbHourglass
    If Index = 0 Then
        SQL = "UPDATE CadProdutoArmazenagemTmp SET" + Chr(13)
        SQL = SQL + "Local = " + AspTip + TxtGridArmazenagem(2) + AspTip + Chr(13)
        SQL = SQL + "WHERE " + Chr(13)
        SQL = SQL + "Empresa = " + AspTip + TxtGridArmazenagem(0) + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    If Index = 2 Then
        SQL = "UPDATE CadProdutoArmazenagemTmp SET " + Chr(13)
        SQL = SQL + " Local = " + AspTip + TxtGridArmazenagem(2) + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayArmazenagem
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    For A = 0 To 3
        TxtGridArmazenagem(A) = ""
    Next A
    TxtGridArmazenagem(0).SetFocus
End Sub
Private Sub DisplayArmazenagem()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " CadProdutoArmazenagemTmp.Empresa As " + DBGridArmazenagem.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadEmpresa.Fantasia As " + DBGridArmazenagem.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoArmazenagemTmp.Local As " + DBGridArmazenagem.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " EstLocal.Nome As " + DBGridArmazenagem.Columns(3).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " CadProdutoArmazenagemTmp,EstLocal,CadEmpresa"
    SQL = SQL + " WHERE CadProdutoArmazenagemTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
    SQL = SQL + " AND   CadProdutoArmazenagemTmp.Local = EstLocal.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY CadProdutoArmazenagemTmp.Empresa"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoArmazenagem.Close
    On Error GoTo 0
    TblGridCadProdutoArmazenagem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridArmazenagem.DataSource = TblGridCadProdutoArmazenagem
    If Not (TblGridCadProdutoArmazenagem.EOF) Then TblGridCadProdutoArmazenagem.MoveFirst
End Sub
Private Sub CmdArmazenagemFirst_Click()
    If Not (TblGridCadProdutoArmazenagem.EOF) Then TblGridCadProdutoArmazenagem.MoveFirst
    CmdArmazenagemFirst.SetFocus
End Sub
Private Sub CmdArmazenagemPrevious_Click()
    On Error Resume Next
    If Not TblGridCadProdutoArmazenagem.BOF Then TblGridCadProdutoArmazenagem.MovePrevious
    If DBGridArmazenagem.Row < 0 Then TblGridCadProdutoArmazenagem.MoveFirst
    CmdArmazenagemPrevious.SetFocus
End Sub
Private Sub CmdArmazenagemNext_Click()
    If Not TblGridCadProdutoArmazenagem.EOF Then TblGridCadProdutoArmazenagem.MoveNext
    If DBGridArmazenagem.Row < 0 Then TblGridCadProdutoArmazenagem.MoveLast
    CmdArmazenagemNext.SetFocus
End Sub
Private Sub CmdArmazenagemLast_Click()
    If Not (TblGridCadProdutoArmazenagem.EOF) Then TblGridCadProdutoArmazenagem.MoveLast
    CmdArmazenagemLast.SetFocus
End Sub
Private Sub DBGridArmazenagem_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 3
        TxtGridArmazenagem(A) = DBGridArmazenagem.Columns(A)
    Next A
    TxtGridArmazenagem(0).SetFocus
End Sub
Private Sub TxtGridArmazenagem_GotFocus(Index As Integer)
    '****************************************************************************************************************************
    If Index = 0 Or Index = 2 Then
        MensStatusBar "[F1]-Grid"
    End If
    '****************************************************************************************************************************
    TxtGridArmazenagem(Index).SelStart = 0
    TxtGridArmazenagem(Index).SelLength = Len(TxtGridArmazenagem(Index))
    TxtGridArmazenagem(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridArmazenagem(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollArmazenagem.Value = ScrollPosicao
    FraArmazenagemNavega.Left = -ScrollArmazenagem.Value
End Sub
Private Sub TxtGridArmazenagem_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridArmazenagem(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridArmazenagem(Index)
            FrmGridCadEmpresa.Show
        End If
    End If
    If Index = 2 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridArmazenagem(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridArmazenagem(Index)
            FrmGridEstLocal.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridArmazenagem_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridArmazenagem(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 0 Then TxtGridArmazenagem(2).SetFocus: Exit Sub
        If Index = 2 Then
            CmdArmazenagem(0).SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridArmazenagem_LostFocus(Index As Integer)
    Dim Masc(3) As String
    Masc(0) = "##"                      'Empresa
    Masc(1) = ""                        'Fantasia
    Masc(2) = "#####"                   'Local
    Masc(3) = ""                        'Armazenagem
    TxtGridArmazenagem(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridArmazenagem(0) = "" And FocoPoint = False Then
        For A = 0 To 3
            TxtGridArmazenagem(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridArmazenagem(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridArmazenagem(Index): Mascara: TxtGridArmazenagem(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " CadProdutoArmazenagemTmp.Empresa As " + DBGridArmazenagem.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadEmpresa.Fantasia As " + DBGridArmazenagem.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoArmazenagemTmp.Local As " + DBGridArmazenagem.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " EstLocal.Nome As " + DBGridArmazenagem.Columns(3).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " CadProdutoArmazenagemTmp,EstLocal,CadEmpresa"
            SQL = SQL + " WHERE CadProdutoArmazenagemTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
            SQL = SQL + " AND   CadProdutoArmazenagemTmp.Local = EstLocal.Codigo " + Chr(13)
            SQL = SQL + " AND  CadProdutoArmazenagemTmp.Empresa = " + AspTip + TxtGridArmazenagem(Index) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 3
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridArmazenagem(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridArmazenagem(A): Mascara: TxtGridArmazenagem(A) = MascRet
                        End If
                    Else
                        TxtGridArmazenagem(A) = ""
                    End If
                Next A
                If Val(EmpresaFixa) <> 0 Then
                    If MVal(TxtGridArmazenagem(0)) <> Val(EmpresaFixa) Then
                        MsgBox "Somente pela Matriz", vbExclamation, "Atenção"
                        For A = 0 To 3
                            TxtGridArmazenagem(A) = ""
                        Next A
                        TxtGridArmazenagem(0).SetFocus
                        Exit Sub
                    End If
                End If
            Else
                Set TblCons = Nothing
                SQL = " SELECT * FROM CadEmpresa " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Codigo = " + AspTip + TxtGridArmazenagem(Index) + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    MsgBox "Não Cadastrado", vbExclamation, "Atenção"
                    TxtGridArmazenagem(Index).SetFocus
                    Set TblCons = Nothing
                    Exit Sub
                Else
                    TxtGridArmazenagem(Index + 1) = TblCons("Fantasia")
                End If
            End If
            Set TblCons = Nothing
        End If
        If Index = 2 Then
            SQL = " SELECT * FROM EstLocal " + Chr(13)
            SQL = SQL + "WHERE " + Chr(13)
            SQL = SQL + "Codigo = " + AspTip + TxtGridArmazenagem(Index) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                MsgBox "Não Cadastrado", vbExclamation, "Atenção"
                TxtGridArmazenagem(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            Else
                TxtGridArmazenagem(Index + 1) = TblCons("Nome")
            End If
        End If
        Set TblCons = Nothing
    End If
End Sub
'*********************************************************************************************************************************
'************************************************** CAMPANHA *********************************************************************
'*********************************************************************************************************************************
Private Sub CmdCampanha_GotFocus(Index As Integer)
    ScrollCampanha.Value = 0
    FraCampanhaNavega.Left = 0
End Sub
Private Sub CmdCampanha_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub CmdCampanha_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdCampanha(Index).SetFocus
End Sub
Private Sub CmdCampanha_Click(Index As Integer)
    If TxtGridCampanha(0) = "" Then
        TxtGridCampanha(0).SetFocus
        Exit Sub
    End If
    If Index = 2 Then
        Msg = MsgBox("Deseja Igualar para para Demais Empresas ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção")
        If Msg = vbNo Then Index = 0
    End If
    Screen.MousePointer = vbHourglass
    If Index = 0 Then
        SQL = "UPDATE CadProdutoCampanhaTmp SET " + Chr(13)
        MascMsg = "": MascTip = "##/##/####": MascCpo = TxtGridCampanha(2): Mascara
        SQL = SQL + " Inicio = " + MascRetSql + ", " + Chr(13)
        MascMsg = "": MascTip = "##/##/####": MascCpo = TxtGridCampanha(3): Mascara
        SQL = SQL + " Final = " + MascRetSql + ", " + Chr(13)
        SQL = SQL + " Quantidade = " + MSqlNum(TxtGridCampanha(4))
        SQL = SQL + "WHERE " + Chr(13)
        SQL = SQL + "Empresa = " + AspTip + TxtGridCampanha(0) + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    If Index = 2 Then
        SQL = "UPDATE CadProdutoCampanhaTmp SET " + Chr(13)
        MascMsg = "": MascTip = "##/##/####": MascCpo = TxtGridCampanha(2): Mascara
        SQL = SQL + " Inicio = " + MascRetSql + ", " + Chr(13)
        MascMsg = "": MascTip = "##/##/####": MascCpo = TxtGridCampanha(3): Mascara
        SQL = SQL + " Final = " + MascRetSql + ", " + Chr(13)
        SQL = SQL + " Quantidade = " + MSqlNum(TxtGridCampanha(4))
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayCampanha
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    For A = 0 To 4
        TxtGridCampanha(A) = ""
    Next A
    TxtGridCampanha(0).SetFocus
End Sub
Private Sub DisplayCampanha()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " CadProdutoCampanhaTmp.Empresa As " + DBGridCampanha.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadEmpresa.Fantasia As " + DBGridCampanha.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCampanhaTmp.Inicio As " + DBGridCampanha.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCampanhaTmp.Final As " + DBGridCampanha.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCampanhaTmp.Quantidade As " + DBGridCampanha.Columns(4).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " CadProdutoCampanhaTmp" + " ," + Chr(13)
    SQL = SQL + " CadEmpresa"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " CadProdutoCampanhaTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY CadProdutoCampanhaTmp.Empresa"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoCampanha.Close
    On Error GoTo 0
    TblGridCadProdutoCampanha.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridCampanha.DataSource = TblGridCadProdutoCampanha
    If Not (TblGridCadProdutoCampanha.EOF) Then TblGridCadProdutoCampanha.MoveFirst
End Sub
Private Sub CmdCampanhaFirst_Click()
    If Not (TblGridCadProdutoCampanha.EOF) Then TblGridCadProdutoCampanha.MoveFirst
    CmdCampanhaFirst.SetFocus
End Sub
Private Sub CmdCampanhaPrevious_Click()
    On Error Resume Next
    If Not TblGridCadProdutoCampanha.BOF Then TblGridCadProdutoCampanha.MovePrevious
    If DBGridCampanha.Row < 0 Then TblGridCadProdutoCampanha.MoveFirst
    CmdCampanhaPrevious.SetFocus
End Sub
Private Sub CmdCampanhaNext_Click()
    If Not TblGridCadProdutoCampanha.EOF Then TblGridCadProdutoCampanha.MoveNext
    If DBGridCampanha.Row < 0 Then TblGridCadProdutoCampanha.MoveLast
    CmdCampanhaNext.SetFocus
End Sub
Private Sub CmdCampanhaLast_Click()
    If Not (TblGridCadProdutoCampanha.EOF) Then TblGridCadProdutoCampanha.MoveLast
    CmdCampanhaLast.SetFocus
End Sub
Private Sub DBGridCampanha_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 4
        TxtGridCampanha(A) = DBGridCampanha.Columns(A)
    Next A
    TxtGridCampanha(0).SetFocus
End Sub
Private Sub TxtGridCampanha_GotFocus(Index As Integer)
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    If Index = 2 Then
        If (TxtGridCampanha(Index) = "" Or MVal(TxtGridCampanha(Index)) = 0) Then
            TxtGridCampanha(Index) = Format(CDate(TblWorkEmp("Data") + 1), "DD/MM/YYYY")
            TxtGridCampanha(Index + 1) = Format(CDate(TblWorkEmp("Data") + 1), "DD/MM/YYYY")
        End If
    End If
    '****************************************************************************************************************************
    TxtGridCampanha(Index).SelStart = 0
    TxtGridCampanha(Index).SelLength = Len(TxtGridCampanha(Index))
    TxtGridCampanha(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridCampanha(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollCampanha.Value = ScrollPosicao
    FraCampanhaNavega.Left = -ScrollCampanha.Value
End Sub
Private Sub TxtGridCampanha_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridCampanha(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridCampanha(Index)
            FrmGridCadEmpresa.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridCampanha_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridCampanha(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 0 Then TxtGridCampanha(2).SetFocus: Exit Sub
        If Index = 4 Then
            If TxtGridCampanha(1) = "" Then TxtGridCampanha(1).SetFocus: Exit Sub
            If TxtGridCampanha(2) = "" Then TxtGridCampanha(2).SetFocus: Exit Sub
            If TxtGridCampanha(3) = "" Then TxtGridCampanha(3).SetFocus: Exit Sub
            If TxtGridCampanha(4) = "" Then TxtGridCampanha(4).SetFocus: Exit Sub
            CmdCampanha(2).SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 4 Then
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridCampanha_LostFocus(Index As Integer)
    Dim Masc(4) As String
    Masc(0) = "##"                      'Empresa
    Masc(1) = ""                        'Fantasia
    Masc(2) = "##/##/####"              'Inicio
    Masc(3) = "##/##/####"              'Final
    Masc(4) = "99999999#"               'Quantidade
    TxtGridCampanha(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridCampanha(0) = "" And FocoPoint = False Then
        For A = 0 To 4
            TxtGridCampanha(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridCampanha(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridCampanha(Index): Mascara: TxtGridCampanha(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " CadProdutoCampanhaTmp.Empresa As " + DBGridCampanha.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadEmpresa.Fantasia As " + DBGridCampanha.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCampanhaTmp.Inicio As " + DBGridCampanha.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCampanhaTmp.Final As " + DBGridCampanha.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCampanhaTmp.Quantidade As " + DBGridCampanha.Columns(4).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " CadProdutoCampanhaTmp" + " ," + Chr(13)
            SQL = SQL + " CadEmpresa"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " CadProdutoCampanhaTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
            SQL = SQL + " AND  CadProdutoCampanhaTmp.Empresa = " + AspTip + TxtGridCampanha(Index) + AspTip        'Não Excluir Localização do Campanha no Tmp
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 4
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridCampanha(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridCampanha(A): Mascara: TxtGridCampanha(A) = MascRet
                        End If
                    Else
                        TxtGridCampanha(A) = ""
                    End If
                Next A
                If Val(EmpresaFixa) <> 0 Then
                    MsgBox "Somente pela Matriz", vbExclamation, "Atenção"
                    For A = 0 To 4
                        TxtGridCampanha(A) = ""
                    Next A
                    TxtGridCampanha(0).SetFocus
                    Exit Sub
                End If
            Else
                Set TblCons = Nothing
                SQL = " SELECT * FROM CadEmpresa " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Codigo = " + AspTip + TxtGridCampanha(Index) + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    MsgBox "Não Cadastrado", vbExclamation, "Atenção"
                    TxtGridCampanha(Index).SetFocus
                    Set TblCons = Nothing
                    Exit Sub
                Else
                    TxtGridCampanha(Index + 1) = TblCons("Fantasia")
                End If
            End If
            Set TblCons = Nothing
        End If
        If Index = 4 Then
            If MVal(TxtGridCampanha(Index)) = 0 Then
                MsgBox "Quantidade Invalida", vbExclamation, "Atenção"
                TxtGridCampanha(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            End If
        End If
    End If
End Sub
'*********************************************************************************************************************************
'************************************************** DEMANDA **********************************************************************
'*********************************************************************************************************************************
Private Sub CmdDemanda_GotFocus(Index As Integer)
    ScrollDemanda.Value = 0
    FraDemandaNavega.Left = 0
End Sub
Private Sub CmdDemanda_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub CmdDemanda_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdDemanda(Index).SetFocus
End Sub
Private Sub CmdDemanda_Click(Index As Integer)
    If TxtGridDemanda(0) = "" Then
        TxtGridDemanda(0).SetFocus
        Exit Sub
    End If
    If Index = 2 Then
        Msg = MsgBox("Deseja Igualar para para Demais Empresas ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção")
        If Msg = vbNo Then Index = 0
    End If
    Screen.MousePointer = vbHourglass
    If Index = 0 Then
        SQL = "UPDATE CadProdutoDemandaTmp SET" + Chr(13)
        SQL = SQL + "Media = " + MSqlNum(TxtGridDemanda(2)) + ", " + Chr(13)
        SQL = SQL + "Trimestral = " + MSqlNum(TxtGridDemanda(3)) + ", " + Chr(13)
        SQL = SQL + "Anual = " + MSqlNum(TxtGridDemanda(4)) + ", " + Chr(13)
        SQL = SQL + "Minimo = " + MSqlNum(TxtGridDemanda(5)) + ", " + Chr(13)
        SQL = SQL + "Maximo = " + MSqlNum(TxtGridDemanda(6)) + ", " + Chr(13)
        SQL = SQL + "Seguranca = " + MSqlNum(TxtGridDemanda(7)) + ", " + Chr(13)
        SQL = SQL + "Mes01 = " + MSqlNum(TxtGridDemanda(8)) + ", " + Chr(13)
        SQL = SQL + "Mes02 = " + MSqlNum(TxtGridDemanda(9)) + ", " + Chr(13)
        SQL = SQL + "Mes03 = " + MSqlNum(TxtGridDemanda(10)) + ", " + Chr(13)
        SQL = SQL + "Mes04 = " + MSqlNum(TxtGridDemanda(11)) + ", " + Chr(13)
        SQL = SQL + "Mes05 = " + MSqlNum(TxtGridDemanda(12)) + ", " + Chr(13)
        SQL = SQL + "Mes06 = " + MSqlNum(TxtGridDemanda(13)) + ", " + Chr(13)
        SQL = SQL + "Mes07 = " + MSqlNum(TxtGridDemanda(14)) + ", " + Chr(13)
        SQL = SQL + "Mes08 = " + MSqlNum(TxtGridDemanda(15)) + ", " + Chr(13)
        SQL = SQL + "Mes09 = " + MSqlNum(TxtGridDemanda(16)) + ", " + Chr(13)
        SQL = SQL + "Mes10 = " + MSqlNum(TxtGridDemanda(17)) + ", " + Chr(13)
        SQL = SQL + "Mes11 = " + MSqlNum(TxtGridDemanda(18)) + ", " + Chr(13)
        SQL = SQL + "Mes12 = " + MSqlNum(TxtGridDemanda(19)) + "  " + Chr(13)
        SQL = SQL + "WHERE " + Chr(13)
        SQL = SQL + "Empresa = " + AspTip + TxtGridDemanda(0) + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    If Index = 2 Then
        SQL = "UPDATE CadProdutoDemandaTmp SET " + Chr(13)
        SQL = SQL + "Media = " + MSqlNum(TxtGridDemanda(2)) + ", " + Chr(13)
        SQL = SQL + "Trimestral = " + MSqlNum(TxtGridDemanda(3)) + ", " + Chr(13)
        SQL = SQL + "Anual = " + MSqlNum(TxtGridDemanda(4)) + ", " + Chr(13)
        SQL = SQL + "Minimo = " + MSqlNum(TxtGridDemanda(5)) + ", " + Chr(13)
        SQL = SQL + "Maximo = " + MSqlNum(TxtGridDemanda(6)) + ", " + Chr(13)
        SQL = SQL + "Seguranca = " + MSqlNum(TxtGridDemanda(7)) + ", " + Chr(13)
        SQL = SQL + "Mes01 = " + MSqlNum(TxtGridDemanda(8)) + ", " + Chr(13)
        SQL = SQL + "Mes02 = " + MSqlNum(TxtGridDemanda(9)) + ", " + Chr(13)
        SQL = SQL + "Mes03 = " + MSqlNum(TxtGridDemanda(10)) + ", " + Chr(13)
        SQL = SQL + "Mes04 = " + MSqlNum(TxtGridDemanda(11)) + ", " + Chr(13)
        SQL = SQL + "Mes05 = " + MSqlNum(TxtGridDemanda(12)) + ", " + Chr(13)
        SQL = SQL + "Mes06 = " + MSqlNum(TxtGridDemanda(13)) + ", " + Chr(13)
        SQL = SQL + "Mes07 = " + MSqlNum(TxtGridDemanda(14)) + ", " + Chr(13)
        SQL = SQL + "Mes08 = " + MSqlNum(TxtGridDemanda(15)) + ", " + Chr(13)
        SQL = SQL + "Mes09 = " + MSqlNum(TxtGridDemanda(16)) + ", " + Chr(13)
        SQL = SQL + "Mes10 = " + MSqlNum(TxtGridDemanda(17)) + ", " + Chr(13)
        SQL = SQL + "Mes11 = " + MSqlNum(TxtGridDemanda(18)) + ", " + Chr(13)
        SQL = SQL + "Mes12 = " + MSqlNum(TxtGridDemanda(19)) + "  " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayDemanda
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    For A = 0 To 19
        TxtGridDemanda(A) = ""
    Next A
    TxtGridDemanda(0).SetFocus
End Sub
Private Sub DisplayDemanda()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Empresa As " + DBGridDemanda.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadEmpresa.Fantasia As " + DBGridDemanda.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Media As " + DBGridDemanda.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Trimestral As " + DBGridDemanda.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Anual As " + DBGridDemanda.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Minimo As " + DBGridDemanda.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Maximo As " + DBGridDemanda.Columns(6).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Seguranca As " + DBGridDemanda.Columns(7).DataField + " ," + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Mes01 As " + DBGridDemanda.Columns(8).DataField + ", " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Mes02 As " + DBGridDemanda.Columns(9).DataField + ", " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Mes03 As " + DBGridDemanda.Columns(10).DataField + ", " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Mes04 As " + DBGridDemanda.Columns(11).DataField + ", " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Mes05 As " + DBGridDemanda.Columns(12).DataField + ", " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Mes06 As " + DBGridDemanda.Columns(13).DataField + ", " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Mes07 As " + DBGridDemanda.Columns(14).DataField + ", " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Mes08 As " + DBGridDemanda.Columns(15).DataField + ", " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Mes09 As " + DBGridDemanda.Columns(16).DataField + ", " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Mes10 As " + DBGridDemanda.Columns(17).DataField + ", " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Mes11 As " + DBGridDemanda.Columns(18).DataField + ", " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Mes12 As " + DBGridDemanda.Columns(19).DataField + "  " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp" + " ," + Chr(13)
    SQL = SQL + " CadEmpresa"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " CadProdutoDemandaTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY CadProdutoDemandaTmp.Empresa"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoDemanda.Close
    On Error GoTo 0
    TblGridCadProdutoDemanda.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridDemanda.DataSource = TblGridCadProdutoDemanda
    If Not (TblGridCadProdutoDemanda.EOF) Then TblGridCadProdutoDemanda.MoveFirst
End Sub
Private Sub CmdDemandaFirst_Click()
    If Not (TblGridCadProdutoDemanda.EOF) Then TblGridCadProdutoDemanda.MoveFirst
    CmdDemandaFirst.SetFocus
End Sub
Private Sub CmdDemandaPrevious_Click()
    On Error Resume Next
    If Not TblGridCadProdutoDemanda.BOF Then TblGridCadProdutoDemanda.MovePrevious
    If DBGridDemanda.Row < 0 Then TblGridCadProdutoDemanda.MoveFirst
    CmdDemandaPrevious.SetFocus
End Sub
Private Sub CmdDemandaNext_Click()
    If Not TblGridCadProdutoDemanda.EOF Then TblGridCadProdutoDemanda.MoveNext
    If DBGridDemanda.Row < 0 Then TblGridCadProdutoDemanda.MoveLast
    CmdDemandaNext.SetFocus
End Sub
Private Sub CmdDemandaLast_Click()
    If Not (TblGridCadProdutoDemanda.EOF) Then TblGridCadProdutoDemanda.MoveLast
    CmdDemandaLast.SetFocus
End Sub
Private Sub DBGridDemanda_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 19
        TxtGridDemanda(A) = DBGridDemanda.Columns(A)
    Next A
    TxtGridDemanda(0).SetFocus
End Sub
Private Sub TxtGridDemanda_GotFocus(Index As Integer)
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    '****************************************************************************************************************************
    TxtGridDemanda(Index).SelStart = 0
    TxtGridDemanda(Index).SelLength = Len(TxtGridDemanda(Index))
    TxtGridDemanda(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridDemanda(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollDemanda.Value = ScrollPosicao
    FraDemandaNavega.Left = -ScrollDemanda.Value
End Sub
Private Sub TxtGridDemanda_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridDemanda(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridDemanda(Index)
            FrmGridCadEmpresa.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridDemanda_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridDemanda(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 0 Then
            If TxtGridDemanda(5).Locked = False Then
               TxtGridDemanda(5).SetFocus: Exit Sub
            Else
               TxtGridDemanda(7).SetFocus: Exit Sub
            End If
        End If
        If Index = 7 Then
            CmdDemanda(0).SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridDemanda_LostFocus(Index As Integer)
    Dim Masc(19) As String
    Masc(0) = "##"                      'Empresa
    Masc(1) = ""                        'Fantasia
    Masc(2) = "9999999#.###"            'Media
    Masc(3) = "9999999#.###"            'Trimestral
    Masc(4) = "9999999#.###"            'Anual
    Masc(5) = "9999999#.###"            'Minimo
    Masc(6) = "9999999#.###"            'Maximo
    Masc(7) = "9999999#.###"            'Seguranca
    Masc(8) = "9999999#.###"            'Mes01
    Masc(9) = "9999999#.###"            'Mes02
    Masc(10) = "9999999#.###"            'Mes03
    Masc(11) = "9999999#.###"            'Mes04
    Masc(12) = "9999999#.###"            'Mes05
    Masc(13) = "9999999#.###"            'Mes06
    Masc(14) = "9999999#.###"            'Mes07
    Masc(15) = "9999999#.###"            'Mes08
    Masc(16) = "9999999#.###"            'Mes09
    Masc(17) = "9999999#.###"            'Mes00
    Masc(18) = "9999999#.###"            'Mes11
    Masc(19) = "9999999#.###"            'Mes12
    TxtGridDemanda(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridDemanda(0) = "" And FocoPoint = False Then
        For A = 0 To 19
            TxtGridDemanda(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridDemanda(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridDemanda(Index): Mascara: TxtGridDemanda(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Empresa As " + DBGridDemanda.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadEmpresa.Fantasia As " + DBGridDemanda.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Media As " + DBGridDemanda.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Trimestral As " + DBGridDemanda.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Anual As " + DBGridDemanda.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Minimo As " + DBGridDemanda.Columns(5).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Maximo As " + DBGridDemanda.Columns(6).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Seguranca As " + DBGridDemanda.Columns(7).DataField + " ," + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Mes01 As " + DBGridDemanda.Columns(8).DataField + ", " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Mes02 As " + DBGridDemanda.Columns(9).DataField + ", " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Mes03 As " + DBGridDemanda.Columns(10).DataField + ", " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Mes04 As " + DBGridDemanda.Columns(11).DataField + ", " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Mes05 As " + DBGridDemanda.Columns(12).DataField + ", " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Mes06 As " + DBGridDemanda.Columns(13).DataField + ", " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Mes07 As " + DBGridDemanda.Columns(14).DataField + ", " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Mes08 As " + DBGridDemanda.Columns(15).DataField + ", " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Mes09 As " + DBGridDemanda.Columns(16).DataField + ", " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Mes10 As " + DBGridDemanda.Columns(17).DataField + ", " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Mes11 As " + DBGridDemanda.Columns(18).DataField + ", " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Mes12 As " + DBGridDemanda.Columns(19).DataField + "  " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp" + " ," + Chr(13)
            SQL = SQL + " CadEmpresa"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " CadProdutoDemandaTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
            SQL = SQL + " AND  CadProdutoDemandaTmp.Empresa = " + AspTip + TxtGridDemanda(Index) + AspTip        'Não Excluir Localização do Demanda no Tmp
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 19
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridDemanda(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridDemanda(A): Mascara: TxtGridDemanda(A) = MascRet
                        End If
                    Else
                        TxtGridDemanda(A) = ""
                    End If
                Next A
                If Val(EmpresaFixa) <> 0 Then
                    'If mval(TxtGridDemanda(0)) <> Val(EmpresaFixa) Then
                    MsgBox "Somente pela Matriz", vbExclamation, "Atenção"
                    For A = 0 To 19
                        TxtGridDemanda(A) = ""
                    Next A
                    TxtGridDemanda(0).SetFocus
                    Exit Sub
                    'End If
                End If
            Else
                Set TblCons = Nothing
                SQL = " SELECT * FROM CadEmpresa " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Codigo = " + AspTip + TxtGridDemanda(Index) + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    MsgBox "Não Cadastrado", vbExclamation, "Atenção"
                    TxtGridDemanda(Index).SetFocus
                    Set TblCons = Nothing
                    Exit Sub
                Else
                    TxtGridDemanda(Index + 1) = TblCons("Fantasia")
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
End Sub
'*********************************************************************************************************************************
'************************************************** CUSTO ************************************************************************
'*********************************************************************************************************************************
Private Sub CmdCusto_GotFocus(Index As Integer)
    ScrollCusto.Value = 0
    FraCustoNavega.Left = 0
End Sub
Private Sub CmdCusto_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub CmdCusto_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdCusto(Index).SetFocus
End Sub
Private Sub CmdCusto_Click(Index As Integer)
    Dim PraticadoOk(50) As Boolean
    '****************************************************************************************************************************
    For A = 1 To 50
        PraticadoOk(A) = False
    Next A
    '****************************************************************************************************************************
    If TxtGridCusto(0) = "" Then
        TxtGridCusto(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    TxtGridCusto(6) = MFormat(TxtGridCusto(6), "#")
    '****************************************************************************************************************************
    Msg = MsgBox("Deseja ajustar também o Preço Praticado ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção")
    If Msg = vbYes Then
          For A = 1 To 45
              PraticadoOk(A) = True
          Next A
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    If DataInferiorOk = True Then
        SQL = " DELETE CadProdutoCustoTmp " + Chr(13)
        SQL = SQL + "WHERE Empresa = " + MSqlStr(TxtGridCusto(0)) + Chr(13)
        SQL = SQL + "AND   Data > " + MSqlDat(Format(CDate(TblWorkEmp("Data") + 1), "DD/MM/YYYY"))
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    CustoProduto (TxtGridCusto(0))
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadProdutoCustoTmp " + Chr(13)
    SQL = SQL + "WHERE Empresa = " + MSqlStr(TxtGridCusto(0)) + Chr(13)
    SQL = SQL + "AND   Data = " + MSqlDat(TxtGridCusto(2))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " SELECT * FROM CadProdutoCustoTmp " + Chr(13)
        SQL = SQL + "WHERE Empresa = " + MSqlStr(TxtGridCusto(0)) + Chr(13)
        SQL = SQL + "AND   Data < " + MSqlDat(TxtGridCusto(2))
        Set TblConsTmp = AbreTabela.SqlSELECT(SQL)
         '************************************************************************************************************************
        SQL = " INSERT INTO  CadProdutoCustoTmp (" + Chr(13)
        SQL = SQL + "Codigo " + ", " + Chr(13)
        SQL = SQL + "Empresa " + ", " + Chr(13)
        SQL = SQL + "Data " + ", " + Chr(13)
        SQL = SQL + "ReposicaoCx " + ", " + Chr(13)
        SQL = SQL + "ReposicaoUn " + ", " + Chr(13)
        SQL = SQL + "ReducaoCustoBase " + ", " + Chr(13)
        SQL = SQL + "FreteTipo " + ", " + Chr(13)
        SQL = SQL + "Frete " + ", " + Chr(13)
        SQL = SQL + "FreteValor " + ", " + Chr(13)
        SQL = SQL + "Ipi " + ", " + Chr(13)
        SQL = SQL + "IpiValor " + ", " + Chr(13)
        SQL = SQL + "Icms " + ", " + Chr(13)
        SQL = SQL + "IcmsValor " + ", " + Chr(13)
        SQL = SQL + "Desconto " + ", " + Chr(13)
        SQL = SQL + "DescontoValor " + ", " + Chr(13)
        SQL = SQL + "DescontoNf " + ", " + Chr(13)
        SQL = SQL + "DescontoMercadoria " + ", " + Chr(13)
        SQL = SQL + "CustoFinal " + ", " + Chr(13)
        SQL = SQL + "CustoIcms " + ", " + Chr(13)
        SQL = SQL + "CustoPrazo " + ", " + Chr(13)
        SQL = SQL + "CustoVista " + ", " + Chr(13)
        SQL = SQL + "CustoDevolucao " + ", " + Chr(13)
        SQL = SQL + "CustoTransferencia " + ", " + Chr(13)
        SQL = SQL + "Margem " + ", " + Chr(13)
        SQL = SQL + "Venda " + ", " + Chr(13)
        SQL = SQL + "Praticado " + ", " + Chr(13)
        SQL = SQL + "Usuario " + ", " + Chr(13)
        SQL = SQL + "Ocorrencia " + ", " + Chr(13)
        SQL = SQL + "Operacional" + ") " + Chr(13)
        SQL = SQL + "VALUES " + "(" + Chr(13)
        SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridCusto(0)) + ", " + Chr(13)
        SQL = SQL + MSqlDat(TxtGridCusto(2)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(3)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(4)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(5)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridCusto(6)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(7)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(8)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(9)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(10)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(11)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(12)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(13)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(14)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(15)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(16)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(17)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(18)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(19)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(20)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(21)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(22)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(23)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(24)) + " , " + Chr(13)
        If PraticadoOk(MVal(TxtGridCusto(0))) = True Then
           SQL = SQL + MSqlNum(PrecoPraticado) + ", " + Chr(13)
        Else
           SQL = SQL + MSqlNum(TblConsTmp("Praticado")) + ", " + Chr(13)
        End If
        SQL = SQL + MSqlStr(UsuarioOracle) + " , " + Chr(13)
        SQL = SQL + AspTip + "AJUSTADO POR ACERTO" + AspTip + " , " + Chr(13)
        SQL = SQL + MSqlNum(CustoOper(TxtGridCusto(0))) + " ) " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Set TblConsTmp = Nothing
    Else
        SQL = "UPDATE CadProdutoCustoTmp SET " + Chr(13)
        SQL = SQL + "Data = " + MSqlDat(TxtGridCusto(2)) + ", " + Chr(13)
        SQL = SQL + "ReposicaoCx = " + MSqlNum(TxtGridCusto(3)) + ", " + Chr(13)
        SQL = SQL + "ReposicaoUn = " + MSqlNum(TxtGridCusto(4)) + ", " + Chr(13)
        SQL = SQL + "ReducaoCustoBase = " + MSqlNum(TxtGridCusto(5)) + ", " + Chr(13)
        SQL = SQL + "FreteTipo = " + MSqlStr(TxtGridCusto(6)) + ", " + Chr(13)
        SQL = SQL + "Frete = " + MSqlNum(TxtGridCusto(7)) + ", " + Chr(13)
        SQL = SQL + "FreteValor = " + MSqlNum(TxtGridCusto(8)) + ", " + Chr(13)
        SQL = SQL + "Ipi = " + MSqlNum(TxtGridCusto(9)) + ", " + Chr(13)
        SQL = SQL + "IpIvaLor = " + MSqlNum(TxtGridCusto(10)) + ", " + Chr(13)
        SQL = SQL + "Icms = " + MSqlNum(TxtGridCusto(11)) + ", " + Chr(13)
        SQL = SQL + "IcmsValor = " + MSqlNum(TxtGridCusto(12)) + ", " + Chr(13)
        SQL = SQL + "Desconto = " + MSqlNum(TxtGridCusto(13)) + ", " + Chr(13)
        SQL = SQL + "DescontoValor = " + MSqlNum(TxtGridCusto(14)) + ", " + Chr(13)
        SQL = SQL + "DescontoNf = " + MSqlNum(TxtGridCusto(15)) + ", " + Chr(13)
        SQL = SQL + "DescontoMercadoria = " + MSqlNum(TxtGridCusto(16)) + ", " + Chr(13)
        SQL = SQL + "CustoFinal = " + MSqlNum(TxtGridCusto(17)) + ", " + Chr(13)
        SQL = SQL + "CustoIcms = " + MSqlNum(TxtGridCusto(18)) + ", " + Chr(13)
        SQL = SQL + "CustoPrazo = " + MSqlNum(TxtGridCusto(19)) + ", " + Chr(13)
        SQL = SQL + "CustoVista = " + MSqlNum(TxtGridCusto(20)) + ", " + Chr(13)
        SQL = SQL + "CustoDevolucao = " + MSqlNum(TxtGridCusto(21)) + ", " + Chr(13)
        SQL = SQL + "CustoTransferencia = " + MSqlNum(TxtGridCusto(22)) + ", " + Chr(13)
        SQL = SQL + "Margem = " + MSqlNum(TxtGridCusto(23)) + ", " + Chr(13)
        SQL = SQL + "Venda = " + MSqlNum(TxtGridCusto(24)) + " , " + Chr(13)
        If PraticadoOk(MVal(TxtGridCusto(0))) = True Then
           SQL = SQL + "Praticado = " + MSqlNum(PrecoPraticado) + " , " + Chr(13)
        End If
        SQL = SQL + "Usuario = " + MSqlStr(UsuarioOracle) + " , " + Chr(13)
        SQL = SQL + "OperAcional = " + MSqlNum(CustoOper(TxtGridCusto(0))) + "   " + Chr(13)
        SQL = SQL + "WHERE Empresa = " + MSqlStr(TxtGridCusto(0)) + Chr(13)
        SQL = SQL + "AND   Data = " + MSqlDat(TxtGridCusto(2))
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    If Index = 0 Then
        Msg = MsgBox("Deseja Igualar para para Demais Empresas ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção")
        If Msg = vbYes Then
            '********************************************************************************************************************
            Screen.MousePointer = vbHourglass
            '********************************************************************************************************************
            SQL = " SELECT Codigo FROM CadEmpresa"
            SQL = SQL + " WHERE Codigo BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("45")
            SQL = SQL + " AND   Codigo <> " + MSqlStr(TxtGridCusto(0))
            If CaminhoCliente = "SAVEG" Then
                If TblWorkEmp("Empresa") = "36" Then
                   SQL = SQL + " AND  Codigo = " + MSqlStr("36")
                Else
                   SQL = SQL + " AND  Codigo <> " + MSqlStr("36")
                End If
            End If
            SQL = SQL + " ORDER BY Codigo"
            Set TblConsEmp = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsEmp.EOF) Then
                TblConsEmp.MoveFirst
                While Not (TblConsEmp.EOF)
                    '************************************************************************************************************
                    If DataInferiorOk = True Then
                        SQL = " DELETE CadProdutoCustoTmp " + Chr(13)
                        SQL = SQL + "WHERE Empresa = " + MSqlStr(TblConsEmp("Codigo")) + Chr(13)
                        SQL = SQL + "AND   Data > " + MSqlDat(Format(CDate(TblWorkEmp("Data") + 1), "DD/MM/YYYY"))
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    '************************************************************************************************************
                    CustoProduto (TblConsEmp("Codigo"))
                    '************************************************************************************************************
                    SQL = " SELECT * FROM CadProdutoCustoTmp " + Chr(13)
                    SQL = SQL + "WHERE Empresa = " + MSqlStr(TblConsEmp("Codigo")) + Chr(13)
                    SQL = SQL + "AND   Data = " + MSqlDat(TxtGridCusto(2))
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If TblCons.EOF Then
                        Set TblCons = Nothing
                        '********************************************************************************************************
                        SQL = " SELECT * FROM CadProdutoCustoTmp " + Chr(13)
                        SQL = SQL + "WHERE Empresa = " + MSqlStr(TblConsEmp("Codigo")) + Chr(13)
                        SQL = SQL + "AND   Data < " + MSqlDat(TxtGridCusto(2))
                        Set TblConsTmp = AbreTabela.SqlSELECT(SQL)
                        '********************************************************************************************************
                        CustoProduto (TblConsEmp("Codigo"))
                        '********************************************************************************************************
                        SQL = " INSERT INTO  CadProdutoCustoTmp (" + Chr(13)
                        SQL = SQL + "Codigo " + ", " + Chr(13)
                        SQL = SQL + "Empresa " + ", " + Chr(13)
                        SQL = SQL + "Data " + ", " + Chr(13)
                        SQL = SQL + "ReposicaoCx " + ", " + Chr(13)
                        SQL = SQL + "ReposicaoUn " + ", " + Chr(13)
                        SQL = SQL + "ReducaoCustoBase " + ", " + Chr(13)
                        SQL = SQL + "FreteTipo " + ", " + Chr(13)
                        SQL = SQL + "Frete " + ", " + Chr(13)
                        SQL = SQL + "FreteValor " + ", " + Chr(13)
                        SQL = SQL + "Ipi " + ", " + Chr(13)
                        SQL = SQL + "IpiValor " + ", " + Chr(13)
                        SQL = SQL + "Icms " + ", " + Chr(13)
                        SQL = SQL + "IcmsValor " + ", " + Chr(13)
                        SQL = SQL + "Desconto " + ", " + Chr(13)
                        SQL = SQL + "DescontoValor " + ", " + Chr(13)
                        SQL = SQL + "DescontoNf " + ", " + Chr(13)
                        SQL = SQL + "DescontoMercadoria " + ", " + Chr(13)
                        SQL = SQL + "CustoFinal " + ", " + Chr(13)
                        SQL = SQL + "CustoIcms " + ", " + Chr(13)
                        SQL = SQL + "CustoPrazo " + ", " + Chr(13)
                        SQL = SQL + "CustoVista " + ", " + Chr(13)
                        SQL = SQL + "CustoDevolucao " + ", " + Chr(13)
                        SQL = SQL + "CustoTransferencia " + ", " + Chr(13)
                        SQL = SQL + "Margem " + ", " + Chr(13)
                        SQL = SQL + "Venda " + ", " + Chr(13)
                        SQL = SQL + "Praticado " + ", " + Chr(13)
                        SQL = SQL + "Usuario " + ", " + Chr(13)
                        SQL = SQL + "Ocorrencia " + ", " + Chr(13)
                        SQL = SQL + "Operacional " + ") " + Chr(13)
                        SQL = SQL + "VALUES " + "(" + Chr(13)
                        SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
                        SQL = SQL + MSqlStr(TblConsEmp("Codigo")) + ", " + Chr(13)
                        SQL = SQL + MSqlDat(TxtGridCusto(2)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(3)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(4)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(5)) + ", " + Chr(13)
                        SQL = SQL + MSqlStr(TxtGridCusto(6)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(7)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(8)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(9)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(10)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(11)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(12)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(13)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(14)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(15)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(16)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(17)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(18)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(19)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(20)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(21)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(22)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(23)) + ", " + Chr(13)
                        SQL = SQL + MSqlNum(TxtGridCusto(24)) + " , " + Chr(13)
                        If PraticadoOk(MVal(TxtGridCusto(0))) = True Then
                           SQL = SQL + MSqlNum(PrecoPraticado) + ", " + Chr(13)
                        Else
                           SQL = SQL + MSqlNum(TblConsTmp("Praticado")) + ", " + Chr(13)
                        End If
                        SQL = SQL + MSqlStr(UsuarioOracle) + " , " + Chr(13)
                        SQL = SQL + AspTip + "AJUSTADO POR ACERTO" + AspTip + " , " + Chr(13)
                        SQL = SQL + MSqlNum(CustoOper(TblConsEmp("Codigo"))) + ")" + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                        Set TblConsTmp = Nothing
                    Else
                        SQL = "UPDATE CadProdutoCustoTmp SET " + Chr(13)
                        SQL = SQL + "Data = " + MSqlDat(TxtGridCusto(2)) + ", " + Chr(13)
                        SQL = SQL + "ReposicaoCx = " + MSqlNum(TxtGridCusto(3)) + ", " + Chr(13)
                        SQL = SQL + "ReposicaoUn = " + MSqlNum(TxtGridCusto(4)) + ", " + Chr(13)
                        SQL = SQL + "ReducaoCustoBase = " + MSqlNum(TxtGridCusto(5)) + ", " + Chr(13)
                        SQL = SQL + "FreteTipo = " + MSqlStr(TxtGridCusto(6)) + ", " + Chr(13)
                        SQL = SQL + "Frete = " + MSqlNum(TxtGridCusto(7)) + ", " + Chr(13)
                        SQL = SQL + "FreteValor = " + MSqlNum(TxtGridCusto(8)) + ", " + Chr(13)
                        SQL = SQL + "Ipi = " + MSqlNum(TxtGridCusto(9)) + ", " + Chr(13)
                        SQL = SQL + "IpiValor = " + MSqlNum(TxtGridCusto(10)) + ", " + Chr(13)
                        SQL = SQL + "Icms = " + MSqlNum(TxtGridCusto(11)) + ", " + Chr(13)
                        SQL = SQL + "IcmsValor = " + MSqlNum(TxtGridCusto(12)) + ", " + Chr(13)
                        SQL = SQL + "Desconto = " + MSqlNum(TxtGridCusto(13)) + ", " + Chr(13)
                        SQL = SQL + "DescontoValor = " + MSqlNum(TxtGridCusto(14)) + ", " + Chr(13)
                        SQL = SQL + "DescontoNf = " + MSqlNum(TxtGridCusto(15)) + ", " + Chr(13)
                        SQL = SQL + "DescontoMercadoria = " + MSqlNum(TxtGridCusto(16)) + ", " + Chr(13)
                        SQL = SQL + "CustoFinal = " + MSqlNum(TxtGridCusto(17)) + ", " + Chr(13)
                        SQL = SQL + "CustoIcms = " + MSqlNum(TxtGridCusto(18)) + ", " + Chr(13)
                        SQL = SQL + "CustoPrazo = " + MSqlNum(TxtGridCusto(19)) + ", " + Chr(13)
                        SQL = SQL + "CustoVista = " + MSqlNum(TxtGridCusto(20)) + ", " + Chr(13)
                        SQL = SQL + "CustoDevolucao = " + MSqlNum(TxtGridCusto(21)) + ", " + Chr(13)
                        SQL = SQL + "CustoTransferencia = " + MSqlNum(TxtGridCusto(22)) + ", " + Chr(13)
                        SQL = SQL + "Margem = " + MSqlNum(TxtGridCusto(23)) + ", " + Chr(13)
                        SQL = SQL + "Venda = " + MSqlNum(TxtGridCusto(24)) + " , " + Chr(13)
                        If PraticadoOk(MVal(TblConsEmp("Codigo"))) = True Then
                            SQL = SQL + "Praticado = " + MSqlNum(PrecoPraticado) + " , " + Chr(13)
                        End If
                        SQL = SQL + "Usuario = " + MSqlStr(UsuarioOracle) + " , " + Chr(13)
                        SQL = SQL + "Operacional = " + MSqlNum(CustoOper(TblConsEmp("Codigo"))) + "   " + Chr(13)
                        SQL = SQL + "WHERE " + Chr(13)
                        SQL = SQL + "Empresa = " + MSqlStr(TblConsEmp("Codigo")) + Chr(13)
                        SQL = SQL + "AND " + Chr(13)
                        SQL = SQL + "Data = " + MSqlDat(TxtGridCusto(2))
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                    End If
                    Set TblCons = Nothing
                    '************************************************************************************************************
                    TblConsEmp.MoveNext
                Wend
            End If
            Set TblConsEmp = Nothing
        End If
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    AlterouMargem = True
    '****************************************************************************************************************************
    If PraticadoOk(MVal(TxtGridCusto(0))) = True Then
        DisplayPraticado
    End If
    DisplayCusto
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    For A = 0 To 26
        TxtGridCusto(A) = ""
    Next A
    TxtGridCusto(0).SetFocus
End Sub
Private Sub DisplayCusto()
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.Empresa As " + DBGridCusto.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadEmpresa.Fantasia As " + DBGridCusto.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.Data As " + DBGridCusto.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.ReposicaoCx As " + DBGridCusto.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.ReposicaoUn As " + DBGridCusto.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.ReducaoCustoBase As " + DBGridCusto.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.FreteTipo As " + DBGridCusto.Columns(6).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.Frete As " + DBGridCusto.Columns(7).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.FreteValor As " + DBGridCusto.Columns(8).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.Ipi As " + DBGridCusto.Columns(9).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.IpiValor As " + DBGridCusto.Columns(10).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.Icms As " + DBGridCusto.Columns(11).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.IcmsValor As " + DBGridCusto.Columns(12).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.Desconto As " + DBGridCusto.Columns(13).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.DescontoValor As " + DBGridCusto.Columns(14).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.DescontoNf As " + DBGridCusto.Columns(15).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.DescontoMercadoria As " + DBGridCusto.Columns(16).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.CustoFinal As " + DBGridCusto.Columns(17).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.CustoIcms As " + DBGridCusto.Columns(18).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.CustoPrazo As " + DBGridCusto.Columns(19).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.CustoVista As " + DBGridCusto.Columns(20).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.CustoDevolucao As " + DBGridCusto.Columns(21).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.CustoTransferencia As " + DBGridCusto.Columns(22).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.Margem As " + DBGridCusto.Columns(23).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.Venda As " + DBGridCusto.Columns(24).DataField + " ,  " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.Usuario As " + DBGridCusto.Columns(25).DataField + " ,  " + Chr(13)
    SQL = SQL + " CadProdutoCustoTmp.Operacional As " + DBGridCusto.Columns(26).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  CadProdutoCustoTmp" + " ," + Chr(13)
    SQL = SQL + " CadEmpresa"
    SQL = SQL + " WHERE CadProdutoCustoTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY CadProdutoCustoTmp.Empresa"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoCusto.Close
    On Error GoTo 0
    TblGridCadProdutoCusto.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridCusto.DataSource = TblGridCadProdutoCusto
    If Not (TblGridCadProdutoCusto.EOF) Then TblGridCadProdutoCusto.MoveFirst
End Sub
Private Sub CmdCustoFirst_Click()
    If Not (TblGridCadProdutoCusto.EOF) Then TblGridCadProdutoCusto.MoveFirst
    CmdCustoFirst.SetFocus
End Sub
Private Sub CmdCustoPrevious_Click()
    On Error Resume Next
    If Not TblGridCadProdutoCusto.BOF Then TblGridCadProdutoCusto.MovePrevious
    If DBGridCusto.Row < 0 Then TblGridCadProdutoCusto.MoveFirst
    CmdCustoPrevious.SetFocus
End Sub
Private Sub CmdCustoNext_Click()
    If Not TblGridCadProdutoCusto.EOF Then TblGridCadProdutoCusto.MoveNext
    If DBGridCusto.Row < 0 Then TblGridCadProdutoCusto.MoveLast
    CmdCustoNext.SetFocus
End Sub
Private Sub CmdCustoLast_Click()
    If Not (TblGridCadProdutoCusto.EOF) Then TblGridCadProdutoCusto.MoveLast
    CmdCustoLast.SetFocus
End Sub
Private Sub DBGridCusto_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 26
        TxtGridCusto(A) = DBGridCusto.Columns(A)
    Next A
    TxtGridCusto(0).SetFocus
End Sub
Private Sub TxtGridCusto_GotFocus(Index As Integer)
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    '****************************************************************************************************************************
    TxtGridCusto(Index).SelStart = 0
    TxtGridCusto(Index).SelLength = Len(TxtGridCusto(Index))
    TxtGridCusto(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        If ListaCusto.Selected(A) = True Then
            ScrollPosicao = ScrollPosicao + TxtGridCusto(A).Width
        End If
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollCusto.Value = ScrollPosicao
    FraCustoNavega.Left = -ScrollCusto.Value
End Sub
Private Sub TxtGridCusto_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridCusto(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridCusto(Index)
            FrmGridCadEmpresa.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridCusto_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridCusto(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 4 Or Index = 5 Or Index = 7 Or Index = 9 Or Index = 11 Or Index = 13 Or Index = 15 Or Index = 16 Or Index = 23 Then
            CustoProduto (TxtGridCusto(0))
        End If
        GoTo ProximoCampo
    End If
    If Index = 6 Then
        If KeyAscii < Asc("0") Or KeyAscii > Asc("3") Then KeyAscii = 0: Exit Sub
    End If
    Exit Sub
ProximoCampo:
    On Error Resume Next
    For A = Index To 23
        If A > 16 Then A = 23
        If A = 13 Then A = 15
        If A = 11 Then A = 13
        If A = 9 Then A = 11
        If A = 7 Then A = 9
        If A = 5 Then A = 7
        If A = 3 Then A = 5
        If A = 0 Then A = 3
        If A <> Index And ListaCusto.Selected(A) = True And TxtGridCusto(A).Locked = False Then
            TxtGridCusto(A).SetFocus
            Exit Sub
        End If
    Next A
    CmdCusto(0).SetFocus
End Sub
Private Sub TxtGridCusto_LostFocus(Index As Integer)
    Dim Masc(26) As String
    Masc(0) = "##"                      'Empresa
    Masc(1) = ""                        'Fantasia
    Masc(2) = "##/##/####"              'Data
    Masc(3) = "99999999#,##"            'ReposicaoCx
    Masc(4) = "999999#,####"            'ReposicaoUn
    Masc(5) = "99#,#"                   'ReducaoCustoBase
    Masc(6) = "#"                       'FreteTipo
    Masc(7) = "99#,#"                   'Frete
    Masc(8) = "999999#,####"            'FreteValor
    Masc(9) = "99#,#"                   'Ipi
    Masc(10) = "999999#,####"           'IpiValor
    Masc(11) = "9#,##"                  'Icms
    Masc(12) = "999999#,####"           'IcmsValor
    Masc(13) = "99#,#"                  'Desconto
    Masc(14) = "999999#,####"           'DescontoValor
    Masc(15) = "99#,#"                  'DescontoNf
    Masc(16) = "99#,#"                  'DescontoMercadoria
    Masc(17) = "999999#,####"           'CustoFinal
    Masc(18) = "999999#,####"           'CustoIcms
    Masc(19) = "99999999#,####"         'CustoPrazo
    Masc(20) = "99999999#,####"         'CustoVista
    Masc(21) = "99999999#,####"         'CustoDevolucao
    Masc(22) = "99999999#,####"         'CustoTransferencia
    Masc(23) = "999#,##"                'Margem
    Masc(24) = "999999#,##"             'Venda
    Masc(25) = ""                       'Custo
    Masc(26) = "999#,##"                'Operacional
    TxtGridCusto(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridCusto(0) = "" And FocoPoint = False Then
        For A = 0 To 26
            TxtGridCusto(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridCusto(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridCusto(Index): Mascara: TxtGridCusto(Index) = MascRet
        End If
        If Index = 4 Or Index = 5 Or Index = 7 Or Index = 9 Or Index = 11 Or Index = 13 Or Index = 15 Or Index = 16 Or Index = 23 Then
            CustoProduto (TxtGridCusto(0))
        End If
        If Index = 0 Then
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.Empresa As " + DBGridCusto.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadEmpresa.Fantasia As " + DBGridCusto.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.Data As " + DBGridCusto.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.ReposicaoCx As " + DBGridCusto.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.ReposicaoUn As " + DBGridCusto.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.ReducaoCustoBase As " + DBGridCusto.Columns(5).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.FreteTipo As " + DBGridCusto.Columns(6).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.Frete As " + DBGridCusto.Columns(7).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.FreteValor As " + DBGridCusto.Columns(8).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.Ipi As " + DBGridCusto.Columns(9).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.IpiValor As " + DBGridCusto.Columns(10).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.Icms As " + DBGridCusto.Columns(11).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.IcmsValor As " + DBGridCusto.Columns(12).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.Desconto As " + DBGridCusto.Columns(13).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.DescontoValor As " + DBGridCusto.Columns(14).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.DescontoNf As " + DBGridCusto.Columns(15).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.DescontoMercadoria As " + DBGridCusto.Columns(16).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.CustoFinal As " + DBGridCusto.Columns(17).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.CustoIcms As " + DBGridCusto.Columns(18).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.CustoPrazo As " + DBGridCusto.Columns(19).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.CustoVista As " + DBGridCusto.Columns(20).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.CustoDevolucao As " + DBGridCusto.Columns(21).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.CustoTransferencia As " + DBGridCusto.Columns(22).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.Margem As " + DBGridCusto.Columns(23).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.Venda As " + DBGridCusto.Columns(24).DataField + " ,  " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.Usuario As " + DBGridCusto.Columns(25).DataField + " ,  " + Chr(13)
            SQL = SQL + " CadProdutoCustoTmp.Operacional As " + DBGridCusto.Columns(26).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  CadProdutoCustoTmp" + " ," + Chr(13)
            SQL = SQL + " CadEmpresa"
            SQL = SQL + " WHERE CadProdutoCustoTmp.Empresa = CadEmpresa.Codigo " + Chr(13)
            SQL = SQL + " AND  CadProdutoCustoTmp.Empresa = " + AspTip + TxtGridCusto(Index) + AspTip
            SQL = SQL + " ORDER BY Data DESC"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 26
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridCusto(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridCusto(A): Mascara: TxtGridCusto(A) = MascRet
                        End If
                    Else
                        TxtGridCusto(A) = ""
                    End If
                Next A
                If Val(EmpresaFixa) <> 0 Then
                    MsgBox "Somente pela Matriz", vbExclamation, "Atenção"
                    For A = 0 To 26
                        TxtGridCusto(A) = ""
                    Next A
                    TxtGridCusto(0).SetFocus
                    Exit Sub
                End If
            Else
                Set TblCons = Nothing
                SQL = " SELECT * FROM CadEmpresa " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Codigo = " + AspTip + TxtGridCusto(Index) + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    MsgBox "Não Cadastrado", vbExclamation, "Atenção"
                    TxtGridCusto(Index).SetFocus
                    Set TblCons = Nothing
                    Exit Sub
                Else
                    TxtGridCusto(Index + 1) = TblCons("Fantasia")
                End If
            End If
            Set TblCons = Nothing
        End If
        If Index = 0 Then
            If CDate(TxtGridCusto(2)) > Format(CDate(TblWorkEmp("Data") + 1), "DD/MM/YYYY") And DataInferiorOk = False Then
                Ms = "ATENÇÃO " + UsuarioOracle + "!!!" + Chr(13) + Chr(13)
                Ms = Ms + "Você está informando uma DATA INFERIOR a " + TxtGridCusto(2) + Chr(13)
                Ms = Ms + "Realmente assumirá esta data como ULTIMA informação ???" + Chr(13) + Chr(13) + Chr(13)
                Ms = Ms + "Caso confirme os Histórios a partir de " + Format(CDate(TxtGridCusto(2)) + 1, "DD/MM/YYYY") + " serão EXCLUIDOS !!!" + Chr(13) + Chr(13)
                Msg = MsgBox(Ms + "DESEJA REALMENTE CONTINUAR ???", vbCritical + vbYesNo + vbDefaultButton2, "Atenção")
                If Msg = vbYes Then DataInferiorOk = True
                If Msg = vbNo Then
                    For A = 0 To 26
                        TxtGridCusto(A) = ""
                    Next A
                    TxtGridCusto(0).SetFocus
                    Exit Sub
                End If
            End If
            TxtGridCusto(2) = Format(CDate(TblWorkEmp("Data") + 1), "DD/MM/YYYY")
            TxtGridCusto(25) = UsuarioOracle
        End If
        If Index = 3 Then
            SQL = " SELECT ConversorFator,CompraFator FROM CadProduto " + Chr(13)
            SQL = SQL + "WHERE " + Chr(13)
            SQL = SQL + "Codigo = " + MSqlStr(TxtCodigo)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            TxtGridCusto(4) = TxtGridCusto(3) / TblCons("CompraFator") * TblCons("ConversorFator")
            MascTip = "999999#,####": MascCpo = TxtGridCusto(4): Mascara: TxtGridCusto(4) = MascRet
            Set TblCons = Nothing
        End If
        If Index = 23 Then
            If MVal(TxtGridCusto(Index)) > 99.99 And MargemBurra = False Then
                MsgBox "Margem Invalida para Margem Inteligente ...", vbExclamation, "Atenção"
                TxtGridCusto(Index) = "0,00"
                TxtGridCusto(Index).SetFocus
            End If
        End If
        If Index = 4 Or Index = 5 Or Index = 7 Or Index = 9 Or Index = 11 Or Index = 13 Or Index = 15 Or Index = 16 Or Index = 23 Then
            CustoProduto (TxtGridCusto(0))
        End If
    End If
End Sub
Public Function CustoProduto(Optional ByVal Empresa As String = "01")
    If MVal(TxtCodigo) = 0 Then Exit Function
    '****************************************************************************************************************************
    Dim VlrReposicaoCx As Double
    Dim VlrFrete As Double
    Dim VlrIpi As Double
    Dim VlrIcms As Double
    Dim VlrDesconto As Double
    Dim VlrCustoFinal As Double
    Dim VlrCustoIcms As Double
    Dim VlrCustoVista As Double
    Dim VlrCustoPrazo As Double
    Dim VlrCustoDevolucao As Double
    Dim VlrCustoTransferencia As Double
    Dim VlrVenda As Double
    '****************************************************************************************************************************
    Aliquota = MVal(LblIcms)
    '****************************************************************************************************************************
    Call CalculaCustoProduto( _
    Empresa, _
    MVal(TxtGridCusto(5)), _
    MVal(TxtGridCusto(4)), VlrReposicaoCx, _
    MVal(TxtGridCusto(7)), VlrFrete, _
    MVal(TxtGridCusto(9)), VlrIpi, _
    MVal(TxtCreditoPisPer), MVal(TxtCreditoCofinsPer), _
    MVal(TxtGridCusto(11)), MVal(LblIcms), VlrIcms, _
    MVal(TxtGridCusto(13)), VlrDesconto, _
    MVal(TxtGridCusto(15)), MVal(TxtGridCusto(16)), _
    MVal(TxtConversorFator), MVal(TxtCompraFator), _
    VlrCustoFinal, _
    VlrCustoIcms, _
    VlrCustoVista, _
    VlrCustoPrazo, _
    VlrCustoDevolucao, _
    VlrCustoTransferencia, _
    MVal(TxtGridCusto(23)), VlrVenda, _
    Lista = "X")
    '****************************************************************************************************************************
    MascTip = "999999#,##": MascCpo = VlrReposicaoCx: Mascara:  TxtGridCusto(3) = MascRet
    MascTip = "999999#,####": MascCpo = VlrFrete: Mascara:  TxtGridCusto(8) = MascRet
    MascTip = "999999#,####": MascCpo = VlrIpi: Mascara:  TxtGridCusto(10) = MascRet
    MascTip = "999999#,####": MascCpo = VlrIcms: Mascara:  TxtGridCusto(12) = MascRet
    MascTip = "999999#,####": MascCpo = VlrDesconto: Mascara:  TxtGridCusto(14) = MascRet
    MascTip = "999999#,####": MascCpo = VlrCustoFinal: Mascara:  TxtGridCusto(17) = MascRet
    MascTip = "999999#,####": MascCpo = VlrCustoIcms: Mascara:  TxtGridCusto(18) = MascRet
    MascTip = "999999#,####": MascCpo = VlrCustoPrazo: Mascara:  TxtGridCusto(19) = MascRet
    MascTip = "999999#,####": MascCpo = VlrCustoVista: Mascara:  TxtGridCusto(20) = MascRet
    MascTip = "999999#,####": MascCpo = VlrCustoDevolucao: Mascara:  TxtGridCusto(21) = MascRet
    MascTip = "999999#,####": MascCpo = VlrCustoTransferencia: Mascara:  TxtGridCusto(22) = MascRet
    MascTip = "999999#,##": MascCpo = VlrVenda: Mascara:  TxtGridCusto(24) = MascRet
    PrecoPraticado = VlrVenda
    '****************************************************************************************************************************
End Function
'*********************************************************************************************************************************
'************************************************** HISTORICO ********************************************************************
'*********************************************************************************************************************************
Private Sub CmdHistorico_GotFocus(Index As Integer)
    ScrollHistorico.Value = 0
    FraHistoricoNavega.Left = 0
End Sub
Private Sub CmdHistorico_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub CmdHistorico_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdHistorico(Index).SetFocus
End Sub
Private Sub ListaHistorico_Click()
    '****************************************************************************************************************************
    For A = 0 To 27
        DBGridHistorico.Columns(A).Visible = False
    Next A
    For A = 0 To 27
        If ListaHistorico.Selected(A) = True Then
            DBGridHistorico.Columns(A).Visible = True
        End If
    Next A
    '****************************************************************************************************************************
End Sub
Private Sub CmdHistorico_Click(Index As Integer)
    '****************************************************************************************************************************
    For A = 0 To 27
        DBGridHistorico.Columns(A).Visible = False
    Next A
    For A = 0 To 27
        If ListaHistorico.Selected(A) = True Then
            DBGridHistorico.Columns(A).Visible = True
        End If
    Next A
    '****************************************************************************************************************************
    SQL = " SELECT * FROM " + Chr(13)
    SQL = SQL + "("
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " CadProdutoCusto.Empresa As " + DBGridHistorico.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadEmpresa.Fantasia As " + DBGridHistorico.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.Data As " + DBGridHistorico.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.Praticado As " + DBGridHistorico.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.ReposicaoCx As " + DBGridHistorico.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.ReposicaoUn As " + DBGridHistorico.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.ReducaoCustoBase As " + DBGridHistorico.Columns(6).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.FreteTipo As " + DBGridHistorico.Columns(7).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.Frete As " + DBGridHistorico.Columns(8).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.FreteValor As " + DBGridHistorico.Columns(9).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.Ipi As " + DBGridHistorico.Columns(10).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.IpiValor As " + DBGridHistorico.Columns(11).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.Icms As " + DBGridHistorico.Columns(12).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.IcmsValor As " + DBGridHistorico.Columns(13).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.Desconto As " + DBGridHistorico.Columns(14).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.DescontoValor As " + DBGridHistorico.Columns(15).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.DescontoNf As " + DBGridHistorico.Columns(16).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.DescontoMercadoria As " + DBGridHistorico.Columns(17).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.CustoFinal As " + DBGridHistorico.Columns(18).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.CustoIcms As " + DBGridHistorico.Columns(19).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.CustoPrazo As " + DBGridHistorico.Columns(20).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.CustoVista As " + DBGridHistorico.Columns(21).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.CustoDevolucao As " + DBGridHistorico.Columns(22).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.CustoTransferencia As " + DBGridHistorico.Columns(23).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.Margem As " + DBGridHistorico.Columns(24).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCusto.Venda As " + DBGridHistorico.Columns(25).DataField + " ,  " + Chr(13)
    SQL = SQL + " CadProdutoCusto.Usuario As " + DBGridHistorico.Columns(26).DataField + " ,  " + Chr(13)
    SQL = SQL + " CadProdutoCusto.Ocorrencia As " + DBGridHistorico.Columns(27).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " CadProdutoCusto" + " ," + Chr(13)
    SQL = SQL + " CadEmpresa"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " CadProdutoCusto.Empresa = CadEmpresa.Codigo " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadProdutoCusto.Codigo = " + MSqlStr(TxtCodigo)
    SQL = SQL + " AND " + Chr(13)
    If OptHistorico(0).Value = True Then
        SQL = SQL + " CadProdutoCusto.Empresa = " + AspTip + TxtGridHistorico(0) + AspTip
    Else
        SQL = SQL + " CadProdutoCusto.Data = " + MSqlDat(TxtGridHistorico(0))
    End If
    '****************************************************************************************************************************
    SQL = SQL + " UNION " + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.Empresa As " + DBGridHistorico.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadEmpresa.Fantasia As " + DBGridHistorico.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.Data As " + DBGridHistorico.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.Praticado As " + DBGridHistorico.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.ReposicaoCx As " + DBGridHistorico.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.ReposicaoUn As " + DBGridHistorico.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.ReducaoCustoBase As " + DBGridHistorico.Columns(6).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.FreteTipo As " + DBGridHistorico.Columns(7).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.Frete As " + DBGridHistorico.Columns(8).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.FreteValor As " + DBGridHistorico.Columns(9).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.Ipi As " + DBGridHistorico.Columns(10).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.IpiValor As " + DBGridHistorico.Columns(11).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.Icms As " + DBGridHistorico.Columns(12).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.IcmsValor As " + DBGridHistorico.Columns(13).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.Desconto As " + DBGridHistorico.Columns(14).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.DescontoValor As " + DBGridHistorico.Columns(15).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.DescontoNf As " + DBGridHistorico.Columns(16).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.DescontoMercadoria As " + DBGridHistorico.Columns(17).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.CustoFinal As " + DBGridHistorico.Columns(18).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.CustoIcms As " + DBGridHistorico.Columns(19).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.CustoPrazo As " + DBGridHistorico.Columns(20).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.CustoVista As " + DBGridHistorico.Columns(21).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.CustoDevolucao As " + DBGridHistorico.Columns(22).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.CustoTransferencia As " + DBGridHistorico.Columns(23).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.Margem As " + DBGridHistorico.Columns(24).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.Venda As " + DBGridHistorico.Columns(25).DataField + " ,  " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.Usuario As " + DBGridHistorico.Columns(26).DataField + " ,  " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.Ocorrencia As " + DBGridHistorico.Columns(27).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor" + " ," + Chr(13)
    SQL = SQL + " CadEmpresa"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.Empresa = CadEmpresa.Codigo " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadProdutoCustoMor.Codigo = " + MSqlStr(TxtCodigo)
    SQL = SQL + " AND " + Chr(13)
    If OptHistorico(0).Value = True Then
        SQL = SQL + " CadProdutoCustoMor.Empresa = " + AspTip + TxtGridHistorico(0) + AspTip
    Else
        SQL = SQL + " CadProdutoCustoMor.Data = " + MSqlDat(TxtGridHistorico(0))
    End If
    '****************************************************************************************************************************
    SQL = SQL + ")"
    SQL = SQL + " ORDER BY Empresa,Data"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoHistorico.Close
    On Error GoTo 0
    TblGridCadProdutoHistorico.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridHistorico.DataSource = TblGridCadProdutoHistorico
    If Not (TblGridCadProdutoHistorico.EOF) Then TblGridCadProdutoHistorico.MoveLast
    '****************************************************************************************************************************
    TxtGridHistorico(0).SetFocus
End Sub
Private Sub CmdHistoricoFirst_Click()
    If Not (TblGridCadProdutoHistorico.EOF) Then TblGridCadProdutoHistorico.MoveFirst
    CmdHistoricoFirst.SetFocus
End Sub
Private Sub CmdHistoricoPrevious_Click()
    On Error Resume Next
    If Not TblGridCadProdutoHistorico.BOF Then TblGridCadProdutoHistorico.MovePrevious
    If DBGridHistorico.Row < 0 Then TblGridCadProdutoHistorico.MoveFirst
    CmdHistoricoPrevious.SetFocus
End Sub
Private Sub CmdHistoricoNext_Click()
    If Not TblGridCadProdutoHistorico.EOF Then TblGridCadProdutoHistorico.MoveNext
    If DBGridHistorico.Row < 0 Then TblGridCadProdutoHistorico.MoveLast
    CmdHistoricoNext.SetFocus
End Sub
Private Sub CmdHistoricoLast_Click()
    If Not (TblGridCadProdutoHistorico.EOF) Then TblGridCadProdutoHistorico.MoveLast
    CmdHistoricoLast.SetFocus
End Sub
Private Sub TxtGridHistorico_GotFocus(Index As Integer)
    TxtGridHistorico(Index).SelStart = 0
    TxtGridHistorico(Index).SelLength = Len(TxtGridHistorico(Index))
    TxtGridHistorico(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridHistorico(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollHistorico.Value = ScrollPosicao
    FraHistoricoNavega.Left = -ScrollHistorico.Value
End Sub
Private Sub TxtGridHistorico_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridHistorico_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdHistorico(0).SetFocus: Exit Sub
End Sub
Private Sub TxtGridHistorico_LostFocus(Index As Integer)
    TxtGridHistorico(Index).BackColor = &H80000018
    MensStatusBar ""
    If OptHistorico(0).Value = True Then
        MascTip = "##": MascCpo = TxtGridHistorico(0): Mascara: TxtGridHistorico(0) = MascRet
    End If
    If OptHistorico(1).Value = True Then
        MascTip = "##/##/####": MascCpo = TxtGridHistorico(0): Mascara: TxtGridHistorico(0) = MascRet
    End If
End Sub
Private Sub OptHistorico_Click(Index As Integer)
    If OptHistorico(0).Value = True Then
        TxtGridHistorico(0) = TblWorkEmp("Empresa")
        TxtGridHistorico(0).Width = 400
    End If
    If OptHistorico(1).Value = True Then
        TxtGridHistorico(0) = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
        TxtGridHistorico(0).Width = 1200
    End If
    TxtGridHistorico(0).SetFocus
End Sub
'*********************************************************************************************************************************
Private Sub ExportarVarejo()
    Msg = MsgBox("Deseja exportar o arquivo para o F:\Varejo\Validade.Txt ???", vbQuestion + vbYesNo, "Atenção")
    If Msg = vbYes Then
        Screen.MousePointer = vbHourglass
        SQL = " SELECT MAX(Codigo) FROM CadEmpresa"
        SQL = SQL + " WHERE Codigo BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("45")
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxEmpresa = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        Titulo = Me.Caption
        For Empresa = 1 To MaxEmpresa
            MascTip = "##": MascCpo = Empresa: Mascara: Lj = MascRet
            Arq = "F:\Varejo\Valido" + Lj + ".Txt"
            Me.Caption = Titulo + " Gerando :" + Arq
            'Open Arq For Input As #2
            'While Not (EOF(2))
            'Line Input #2, WW
            'SQL = " INSERT INTO CadProdutoValidade (Codigo,Empresa,Validade)"
            'SQL = SQL + "VALUES ("
            'SQL = SQL + AspTip + Mid(WW, 1, 7) + AspTip + ","
            'SQL = SQL + AspTip + Lj + AspTip + ","
            'SQL = SQL + AspTip + Mid(WW, 9, 6) + AspTip + ")"
            AbreTabela.SqlSELECT (SQL)
            'On Error Resume Next
            'On Error GoTo 0
            'Wend
            'Close 2
            'GoTo 100
            SQL = " SELECT Codigo,Validade  FROM CadProdutoValidade WHERE Empresa = " + AspTip + Lj + AspTip + " ORDER BY Codigo"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                Open Arq For Output As #1
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    Print #1, TblCons("Codigo"); " ";
                    MascTip = "######": MascCpo = MNull(TblCons("Validade")): Mascara
                    Print #1, MascRet
                    TblCons.MoveNext
                Wend
                Close #1
            End If
100
        Next Empresa
        Me.Caption = Titulo
        Screen.MousePointer = 0
    End If
    Ativa_Botao
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub


