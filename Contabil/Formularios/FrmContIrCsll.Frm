VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmContIrCsll 
   Caption         =   "Cadastro da Geração do Ir e Csll"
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
   Icon            =   "FrmContIrCsll.frx":0000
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
         Left            =   60
         TabIndex        =   1
         Top             =   150
         Width           =   11235
         _ExtentX        =   19817
         _ExtentY        =   7541
         _Version        =   393216
         TabHeight       =   520
         TabCaption(0)   =   "Cadastro"
         TabPicture(0)   =   "FrmContIrCsll.frx":08CA
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "FraCadastro"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "IR"
         TabPicture(1)   =   "FrmContIrCsll.frx":08E6
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FraCadastroIr"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "CSLL"
         TabPicture(2)   =   "FrmContIrCsll.frx":0902
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "FraCadastroCsll"
         Tab(2).ControlCount=   1
         Begin VB.Frame FraCadastro 
            Height          =   3800
            Left            =   120
            TabIndex        =   2
            Top             =   350
            Width           =   11000
            Begin VB.TextBox TxtCsllAliquota 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1350
               MaxLength       =   11
               TabIndex        =   14
               Top             =   2700
               Width           =   1320
            End
            Begin VB.TextBox TxtIrAdcionalTeto 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   4600
               MaxLength       =   16
               TabIndex        =   12
               Top             =   1950
               Width           =   1920
            End
            Begin VB.TextBox TxtIrAliquota 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1350
               MaxLength       =   11
               TabIndex        =   10
               Top             =   1950
               Width           =   1320
            End
            Begin VB.TextBox TxtTipoMta 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   6000
               MaxLength       =   1
               TabIndex        =   8
               Top             =   1200
               Width           =   250
            End
            Begin VB.TextBox TxtData 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1350
               MaxLength       =   10
               TabIndex        =   6
               Top             =   1200
               Width           =   1200
            End
            Begin VB.TextBox TxtEmpresa 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   3900
               Locked          =   -1  'True
               MaxLength       =   2
               TabIndex        =   81
               Top             =   450
               Width           =   420
            End
            Begin VB.TextBox TxtRegistro 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1350
               MaxLength       =   10
               TabIndex        =   4
               Top             =   450
               Width           =   1200
            End
            Begin Threed.SSCommand CmdImpOk 
               Height          =   915
               Left            =   9360
               TabIndex        =   84
               ToolTipText     =   "Imprimir o Relatório"
               Top             =   2640
               Width           =   1065
               _Version        =   65536
               _ExtentX        =   1879
               _ExtentY        =   1614
               _StockProps     =   78
               Caption         =   "&Relatório"
               Outline         =   0   'False
               Picture         =   "FrmContIrCsll.frx":091E
            End
            Begin VB.Image Image1 
               BorderStyle     =   1  'Fixed Single
               Height          =   1575
               Left            =   9000
               Picture         =   "FrmContIrCsll.frx":0C38
               Stretch         =   -1  'True
               Top             =   400
               Width           =   1635
            End
            Begin VB.Label LblCsllAliquota 
               AutoSize        =   -1  'True
               Caption         =   "&CSLL Aliquota :"
               Height          =   210
               Left            =   150
               TabIndex        =   13
               Top             =   2700
               Width           =   1110
            End
            Begin VB.Label LblIrAdcionalTeto 
               AutoSize        =   -1  'True
               Caption         =   "&IR.Adcional Teto :"
               Height          =   210
               Left            =   3100
               TabIndex        =   11
               Top             =   1950
               Width           =   1260
            End
            Begin VB.Label LblTipoMta 
               AutoSize        =   -1  'True
               Caption         =   "&Tipo (M)ensal  (T)rimestral    (A)nual   :"
               Height          =   210
               Left            =   3100
               TabIndex        =   7
               Top             =   1200
               Width           =   2790
            End
            Begin VB.Label LblData 
               AutoSize        =   -1  'True
               Caption         =   "&Data :"
               Height          =   210
               Left            =   150
               TabIndex        =   5
               Top             =   1200
               Width           =   420
            End
            Begin VB.Label LblEmpresaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4320
               TabIndex        =   82
               Top             =   450
               Width           =   4425
            End
            Begin VB.Label LblEmpresa 
               AutoSize        =   -1  'True
               Caption         =   "&Empresa :"
               Height          =   210
               Left            =   3100
               TabIndex        =   80
               Top             =   450
               Width           =   720
            End
            Begin VB.Label LblRegistro 
               AutoSize        =   -1  'True
               Caption         =   "&Registro :"
               Height          =   210
               Left            =   150
               TabIndex        =   3
               Top             =   450
               Width           =   690
            End
            Begin VB.Label LblIrAliquota 
               AutoSize        =   -1  'True
               Caption         =   "&IR.Aliquota :"
               Height          =   210
               Left            =   150
               TabIndex        =   9
               Top             =   1950
               Width           =   855
            End
         End
         Begin VB.Frame FraCadastroIr 
            Height          =   3800
            Left            =   -74880
            TabIndex        =   15
            Top             =   350
            Width           =   11000
            Begin VB.TextBox TxtIrAdcionalCredito 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   8800
               MaxLength       =   16
               TabIndex        =   42
               Top             =   3450
               Width           =   1920
            End
            Begin VB.TextBox TxtDiferencaIr 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   5000
               MaxLength       =   16
               TabIndex        =   40
               ToolTipText     =   "Diferença de IR devida pela Mudança de coeficiente sobre a Receita Bruta"
               Top             =   3450
               Width           =   1920
            End
            Begin VB.TextBox TxtIrBaseCalculo 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1600
               MaxLength       =   16
               TabIndex        =   38
               Top             =   3450
               Width           =   1920
            End
            Begin VB.Frame FraIrPrincipal 
               Caption         =   "FraIrPrincipal"
               Height          =   3105
               Left            =   250
               TabIndex        =   16
               Top             =   350
               Width           =   10500
               Begin VB.Frame FraIr 
                  Caption         =   "FraIr"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   17
                  Top             =   150
                  Width           =   10300
                  Begin VB.HScrollBar ScrollIr 
                     Height          =   255
                     LargeChange     =   1100
                     Left            =   2700
                     Max             =   6010
                     SmallChange     =   600
                     TabIndex        =   23
                     Top             =   2340
                     Width           =   7400
                  End
                  Begin VB.Frame FraIrBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   18
                     Top             =   2300
                     Width           =   1300
                     Begin Threed.SSCommand CmdIr 
                        Height          =   300
                        Index           =   0
                        Left            =   0
                        TabIndex        =   19
                        ToolTipText     =   "Incluir/Alterar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContIrCsll.frx":25B5
                     End
                     Begin Threed.SSCommand CmdIr 
                        Height          =   300
                        Index           =   1
                        Left            =   300
                        TabIndex        =   20
                        ToolTipText     =   "Excluir"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContIrCsll.frx":28CF
                     End
                     Begin Threed.SSCommand CmdIr 
                        Height          =   300
                        Index           =   2
                        Left            =   600
                        TabIndex        =   21
                        ToolTipText     =   "Classificar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContIrCsll.frx":2A29
                     End
                  End
                  Begin VB.Frame FraIrBase 
                     Caption         =   "FraIrBase"
                     Height          =   2100
                     Left            =   680
                     TabIndex        =   24
                     Top             =   120
                     Width           =   9500
                     Begin VB.Frame FraIrNavega 
                        Caption         =   "FraIrNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   25
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridIr 
                           Bindings        =   "FrmContIrCsll.frx":2FC3
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   26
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
                              DataField       =   "Redutor"
                              Caption         =   "Redutor"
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
                              DataField       =   "Descricao"
                              Caption         =   "Descrição das Deduções"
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
                              DataField       =   "Valor"
                              Caption         =   "Valor Deduções"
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
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   705,26
                              EndProperty
                              BeginProperty Column02 
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   4995,213
                              EndProperty
                              BeginProperty Column03 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1305,071
                              EndProperty
                           EndProperty
                        End
                     End
                     Begin VB.Frame FraIrDados 
                        Caption         =   "                                                                                           FraIrDados"
                        Height          =   500
                        Left            =   200
                        TabIndex        =   27
                        Top             =   1500
                        Width           =   13300
                        Begin VB.TextBox TxtGridIr 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   3
                           Left            =   1215
                           TabIndex        =   31
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridIr 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   2
                           Left            =   930
                           Locked          =   -1  'True
                           TabIndex        =   30
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridIr 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           TabIndex        =   29
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridIr 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   360
                           TabIndex        =   28
                           Top             =   0
                           Width           =   280
                        End
                     End
                  End
                  Begin VB.CommandButton CmdIrFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContIrCsll.frx":2FDB
                     Style           =   1  'Graphical
                     TabIndex        =   32
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdIrPrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContIrCsll.frx":38A5
                     Style           =   1  'Graphical
                     TabIndex        =   33
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdIrNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContIrCsll.frx":416F
                     Style           =   1  'Graphical
                     TabIndex        =   34
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdIrLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContIrCsll.frx":4A39
                     Style           =   1  'Graphical
                     TabIndex        =   35
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin MSComctlLib.Slider CmdIrScroll 
                     Height          =   1335
                     Left            =   450
                     TabIndex        =   36
                     Top             =   420
                     Width           =   285
                     _ExtentX        =   503
                     _ExtentY        =   2355
                     _Version        =   393216
                     OLEDropMode     =   1
                     Orientation     =   1
                     TickStyle       =   3
                  End
                  Begin Threed.SSCommand CmdIr 
                     Height          =   540
                     Index           =   3
                     Left            =   60
                     TabIndex        =   22
                     ToolTipText     =   "Atualizar Valores"
                     Top             =   2160
                     Width           =   540
                     _Version        =   65536
                     _ExtentX        =   953
                     _ExtentY        =   953
                     _StockProps     =   78
                     AutoSize        =   1
                     Picture         =   "FrmContIrCsll.frx":5303
                  End
               End
            End
            Begin VB.Label LblIrAdcionalCredito 
               AutoSize        =   -1  'True
               Caption         =   "&Adicional de Credito :"
               Height          =   210
               Left            =   7200
               TabIndex        =   41
               Top             =   3450
               Width           =   1530
            End
            Begin VB.Label LblDiferencaIr 
               AutoSize        =   -1  'True
               Caption         =   "&Diferença IR :"
               Height          =   210
               Left            =   3900
               TabIndex        =   39
               Top             =   3450
               Width           =   975
            End
            Begin VB.Label LblIrBaseCalculo 
               AutoSize        =   -1  'True
               Caption         =   "&Base de Calculo :"
               Height          =   210
               Left            =   250
               TabIndex        =   37
               Top             =   3450
               Width           =   1260
            End
         End
         Begin VB.Frame FraCadastroCsll 
            Height          =   3800
            Left            =   -74880
            TabIndex        =   43
            Top             =   350
            Width           =   11000
            Begin VB.Frame FraCsllPrincipal 
               Caption         =   "FraCsllPrincipal"
               Height          =   3105
               Left            =   250
               TabIndex        =   44
               Top             =   350
               Width           =   10500
               Begin VB.Frame FraCsll 
                  Caption         =   "FraCsll"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   45
                  Top             =   150
                  Width           =   10300
                  Begin VB.HScrollBar ScrollCsll 
                     Height          =   255
                     LargeChange     =   1100
                     Left            =   2700
                     Max             =   6010
                     SmallChange     =   600
                     TabIndex        =   51
                     Top             =   2340
                     Width           =   7400
                  End
                  Begin VB.Frame FraCsllBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   46
                     Top             =   2300
                     Width           =   1300
                     Begin Threed.SSCommand CmdCsll 
                        Height          =   300
                        Index           =   0
                        Left            =   0
                        TabIndex        =   47
                        ToolTipText     =   "Incluir/Alterar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContIrCsll.frx":5BDD
                     End
                     Begin Threed.SSCommand CmdCsll 
                        Height          =   300
                        Index           =   1
                        Left            =   300
                        TabIndex        =   48
                        ToolTipText     =   "Excluir"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContIrCsll.frx":5EF7
                     End
                     Begin Threed.SSCommand CmdCsll 
                        Height          =   300
                        Index           =   2
                        Left            =   600
                        TabIndex        =   49
                        ToolTipText     =   "Classificar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContIrCsll.frx":6051
                     End
                  End
                  Begin VB.Frame FraCsllBase 
                     Caption         =   "FraCsllBase"
                     Height          =   2100
                     Left            =   680
                     TabIndex        =   52
                     Top             =   120
                     Width           =   9500
                     Begin VB.Frame FraCsllNavega 
                        Caption         =   "FraCsllNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   53
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridCsll 
                           Bindings        =   "FrmContIrCsll.frx":65EB
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   83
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
                              DataField       =   "Redutor"
                              Caption         =   "Redutor"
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
                              DataField       =   "Descricao"
                              Caption         =   "Descricao das Deduções"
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
                              DataField       =   "Valor"
                              Caption         =   "Valor Deduções"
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
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   705,26
                              EndProperty
                              BeginProperty Column02 
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   4995,213
                              EndProperty
                              BeginProperty Column03 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1305,071
                              EndProperty
                           EndProperty
                        End
                     End
                     Begin VB.Frame FraCsllDados 
                        Caption         =   "                                                                                           FraCsllDados"
                        Height          =   500
                        Left            =   200
                        TabIndex        =   54
                        Top             =   1500
                        Width           =   13300
                        Begin VB.TextBox TxtGridCsll 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   3
                           Left            =   1215
                           TabIndex        =   58
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCsll 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   2
                           Left            =   930
                           TabIndex        =   57
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCsll 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           TabIndex        =   56
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridCsll 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   360
                           TabIndex        =   55
                           Top             =   0
                           Width           =   280
                        End
                     End
                  End
                  Begin VB.CommandButton CmdCsllFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContIrCsll.frx":6603
                     Style           =   1  'Graphical
                     TabIndex        =   59
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdCsllPrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContIrCsll.frx":6ECD
                     Style           =   1  'Graphical
                     TabIndex        =   60
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdCsllNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContIrCsll.frx":7797
                     Style           =   1  'Graphical
                     TabIndex        =   61
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdCsllLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContIrCsll.frx":8061
                     Style           =   1  'Graphical
                     TabIndex        =   62
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin MSComctlLib.Slider CmdCsllScroll 
                     Height          =   1335
                     Left            =   450
                     TabIndex        =   63
                     Top             =   420
                     Width           =   285
                     _ExtentX        =   503
                     _ExtentY        =   2355
                     _Version        =   393216
                     OLEDropMode     =   1
                     Orientation     =   1
                     TickStyle       =   3
                  End
                  Begin Threed.SSCommand CmdCsll 
                     Height          =   540
                     Index           =   3
                     Left            =   60
                     TabIndex        =   50
                     ToolTipText     =   "Atualizar Valores"
                     Top             =   2160
                     Width           =   540
                     _Version        =   65536
                     _ExtentX        =   953
                     _ExtentY        =   953
                     _StockProps     =   78
                     AutoSize        =   1
                     Picture         =   "FrmContIrCsll.frx":892B
                  End
               End
            End
            Begin VB.TextBox TxtCsllAdcionalCredito 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   8800
               MaxLength       =   16
               TabIndex        =   67
               ToolTipText     =   "Adição de Creditos de CSLL sobre Depreciação utilizado anteriormente"
               Top             =   3450
               Width           =   1920
            End
            Begin VB.TextBox TxtCsllBaseCalculo 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1600
               MaxLength       =   16
               TabIndex        =   65
               Top             =   3450
               Width           =   1920
            End
            Begin VB.Label LblCsllAdcionalCredito 
               AutoSize        =   -1  'True
               Caption         =   "&Adicional de Credito :"
               Height          =   210
               Left            =   7200
               TabIndex        =   66
               Top             =   3450
               Width           =   1530
            End
            Begin VB.Label LblCsllBaseCalculo 
               AutoSize        =   -1  'True
               Caption         =   "&Base de Calculo :"
               Height          =   210
               Left            =   240
               TabIndex        =   64
               Top             =   3450
               Width           =   1260
            End
         End
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   68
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
         TabIndex        =   69
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContIrCsll.frx":9205
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   70
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContIrCsll.frx":9957
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   71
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
         TabIndex        =   72
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContIrCsll.frx":A0A9
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   73
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContIrCsll.frx":A7FB
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   74
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmContIrCsll.frx":AF4D
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   315
         Left            =   5535
         TabIndex        =   75
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   7360
         TabIndex        =   76
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10980
         Top             =   5520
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
               Picture         =   "FrmContIrCsll.frx":B4E7
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContIrCsll.frx":B803
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContIrCsll.frx":BB1F
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContIrCsll.frx":BE3B
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContIrCsll.frx":C717
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContIrCsll.frx":CA33
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContIrCsll.frx":CE87
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContIrCsll.frx":D2DB
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContIrCsll.frx":D5F7
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   78
         ToolTipText     =   "Efetivar"
         Top             =   4500
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmContIrCsll.frx":D911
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
         TabIndex        =   79
         Top             =   4770
         Width           =   10500
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   77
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
            Object.Visible         =   0   'False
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
Attribute VB_Name = "FrmContIrCsll"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblContIrCsll As Recordset
Dim TblContIrCsllAux As Recordset
Dim Registro As String
Dim TabelaCriada As String
'********************************************************************************************************************************
'************************************************* IR ***************************************************************************
'********************************************************************************************************************************
Dim ColunaIRSel As String
Dim WithEvents TblGridContIrDeducao As Recordset
Attribute TblGridContIrDeducao.VB_VarHelpID = -1
'********************************************************************************************************************************
'************************************************* CSLL *************************************************************************
'********************************************************************************************************************************
Dim ColunaCsllSel As String
Dim WithEvents TblGridContCsllDeducao As Recordset
Attribute TblGridContCsllDeducao.VB_VarHelpID = -1

'********************************************************************************************************************************
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    '********************************************* IR ***************************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "ContIrDeducaoTmp"
    IndiceTmp = "Registro, Sequencia"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* IR ***************************************************************************
    '****************************************************************************************************************************
    Set TblGridContIrDeducao = New Recordset
    '****************************************************************************************************************************
    '********************************************* CSLL *************************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "ContCsllDeducaoTmp"
    IndiceTmp = "Registro, Sequencia"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* CSLL *************************************************************************
    '****************************************************************************************************************************
    Set TblGridContCsllDeducao = New Recordset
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
    TabNavegacao.Enabled = False
    '********************************************************************************
    '                    HELP
    '********************************************************************************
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
    '********************************************************************************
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
    TxtRegistro.Enabled = True
    TxtEmpresa.Enabled = True
    TxtData.Enabled = True
    TxtTipoMta.Enabled = True
    TxtIrAliquota.Enabled = True
    TxtIrAdcionalTeto.Enabled = True
    TxtCsllAliquota.Enabled = True
    TxtIrBaseCalculo.Enabled = True
    TxtDiferencaIr.Enabled = True
    TxtIrAdcionalCredito.Enabled = True
    TxtCsllBaseCalculo.Enabled = True
    TxtCsllAdcionalCredito.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtData.Enabled = False
    TxtTipoMta.Enabled = False
    TxtIrAliquota.Enabled = False
    TxtIrAdcionalTeto.Enabled = False
    TxtCsllAliquota.Enabled = False
    TxtIrBaseCalculo.Enabled = False
    TxtDiferencaIr.Enabled = False
    TxtIrAdcionalCredito.Enabled = False
    TxtCsllBaseCalculo.Enabled = False
    TxtCsllAdcionalCredito.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblContIrCsll.EOF Or TblContIrCsll.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM ContIrCsll WHERE Registro = " + MSqlStr(TblContIrCsll("Registro"))
    Set TblContIrCsllAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblContIrCsllAux("Registro"))) Then TxtRegistro = Trim(TblContIrCsllAux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblContIrCsllAux("Empresa"))) Then TxtEmpresa = Trim(TblContIrCsllAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblContIrCsllAux("Data"))) Then TxtData = Trim(TblContIrCsllAux("Data")) Else TxtData = ""
    If Not (IsNull(TblContIrCsllAux("TipoMta"))) Then TxtTipoMta = Trim(TblContIrCsllAux("TipoMta")) Else TxtTipoMta = ""
    If Not (IsNull(TblContIrCsllAux("IrAliquota"))) Then TxtIrAliquota = MFormat(TblContIrCsllAux("IrAliquota"), "999999#,###")
    If Not (IsNull(TblContIrCsllAux("IrAdcionalTeto"))) Then TxtIrAdcionalTeto = MFormat(TblContIrCsllAux("IrAdcionalTeto"), "999999999999#,##")
    If Not (IsNull(TblContIrCsllAux("CsllAliquota"))) Then TxtCsllAliquota = MFormat(TblContIrCsllAux("CsllAliquota"), "999999#,###")
    If Not (IsNull(TblContIrCsllAux("IrBaseCalculo"))) Then TxtIrBaseCalculo = MFormat(TblContIrCsllAux("IrBaseCalculo"), "999999999999#,##")
    If Not (IsNull(TblContIrCsllAux("DiferencaIr"))) Then TxtDiferencaIr = MFormat(TblContIrCsllAux("DiferencaIr"), "999999999999#,##")
    If Not (IsNull(TblContIrCsllAux("IrAdcionalCredito"))) Then TxtIrAdcionalCredito = MFormat(TblContIrCsllAux("IrAdcionalCredito"), "999999999999#,##")
    If Not (IsNull(TblContIrCsllAux("CsllBaseCalculo"))) Then TxtCsllBaseCalculo = MFormat(TblContIrCsllAux("CsllBaseCalculo"), "999999999999#,##")
    If Not (IsNull(TblContIrCsllAux("CsllAdcionalCredito"))) Then TxtCsllAdcionalCredito = MFormat(TblContIrCsllAux("CsllAdcionalCredito"), "999999999999#,##")
    DescricaoEmpresa
    Registro = TxtRegistro
    DispLblNavegacao
    '****************************************************************************************************************************
    TxtIrAdcionalCredito.ToolTipText = "Calculo adicional acima de R$ " + Trim(TxtIrAdcionalTeto) + " , valor da diferença da base * 10%."
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DisplayIR
    '****************************************************************************************************************************
    DisplayCsll
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtRegistro Then Exit Sub
    TabelaCriada = TxtRegistro
    '****************************************************************************************************************************
    '********************************************* IR ***************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE ContIrDeducaoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContIrDeducaoTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + " ContIrDeducao " + Chr(13)
    SQL = SQL + " WHERE " + " Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraIrDados.Enabled = True
    Else
        FraIrDados.Enabled = False
    End If
    '****************************************************************************************************************************
    '********************************************* CSLL *************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE ContCsllDeducaoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContCsllDeducaoTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + " ContCsllDeducao " + Chr(13)
    SQL = SQL + " WHERE " + " Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraCsllDados.Enabled = True
    Else
        FraCsllDados.Enabled = False
    End If
End Sub
Private Sub DispLblNavegacao()
    If TxtRegistro <> "" Then
        LblNavegacao = TxtRegistro + " " + TxtData
        LblNavegacao.Visible = True
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtRegistro = "" Then Exit Sub
    Botao_Gravar
    For A = 0 To 3
        TxtGridIr(A) = ""
    Next A
    For A = 0 To 3
        TxtGridCsll(A) = ""
    Next A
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "##########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoMta": CpoTxt(NCpo) = TxtTipoMta: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "IrAliquota": CpoTxt(NCpo) = TxtIrAliquota: CpoMas(NCpo) = "999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "IrAdcionalTeto": CpoTxt(NCpo) = TxtIrAdcionalTeto: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CsllAliquota": CpoTxt(NCpo) = TxtCsllAliquota: CpoMas(NCpo) = "999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "IrBaseCalculo": CpoTxt(NCpo) = TxtIrBaseCalculo: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DiferencaIr": CpoTxt(NCpo) = TxtDiferencaIr: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IrAdcionalCredito": CpoTxt(NCpo) = TxtIrAdcionalCredito: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CsllBaseCalculo": CpoTxt(NCpo) = TxtCsllBaseCalculo: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CsllAdcionalCredito": CpoTxt(NCpo) = TxtCsllAdcionalCredito: CpoMas(NCpo) = "999999999999#.##"
    '****************************************************************************************************************************
    '********************************************* IR ***************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE FROM ContIrDeducao WHERE Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* CSLL *************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE FROM ContCsllDeducao WHERE Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE FROM ContIrCsll WHERE Registro = " + MSqlStr(TxtRegistro)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO ContIrCsll(" + Chr(13)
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
        '********************************************* IR ***************************************************************************
        '****************************************************************************************************************************
        SQL = "INSERT INTO ContIrDeducao "
        SQL = SQL + " SELECT * FROM ContIrDeducaoTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '********************************************* CSLL *************************************************************************
        '****************************************************************************************************************************
        SQL = "INSERT INTO ContCsllDeducao "
        SQL = SQL + " SELECT * FROM ContCsllDeducaoTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE ContIrCsll SET " + Chr(13)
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
        '****************************************************************************************************************************
        '********************************************* IR ***************************************************************************
        '****************************************************************************************************************************
        SQL = "INSERT INTO ContIrDeducao "
        SQL = SQL + " SELECT * FROM ContIrDeducaoTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '********************************************* CSLL *************************************************************************
        '****************************************************************************************************************************
        SQL = "INSERT INTO ContCsllDeducao "
        SQL = SQL + " SELECT * FROM ContCsllDeducaoTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        Screen.MousePointer = 0
    End If
    GoTo ExitSub
Integridade:
    On Error GoTo 0
    If Left(Err.Description, 9) = "ORA-02292" Then
        MsErr = UCase(CStr(Mid(Err.Description, 11)))
        Ms = Mid(MsErr, InStr(MsErr, "("))
        MsgBox Ms, vbCritical, "Atenção!"
        Screen.MousePointer = 0
    Else
        Ms = Err.Description
        MsgBox Ms, vbCritical, "Atenção!"
    End If
    '****************************************************************************************************************************
    Arquivo.RollbackTrans
    '****************************************************************************************************************************
    Exit Sub
ExitSub:
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
End Sub
Private Sub Limpa_Campos()
    '****************************************************************************************************************************
    If Opcao <> "C" Then TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    If TxtRegistro = "" Then Exit Sub
    FocoPoint = False
    TxtRegistro = ""
    TxtEmpresa = ""
    TxtData = ""
    TxtTipoMta = ""
    TxtIrAliquota = ""
    TxtIrAdcionalTeto = ""
    TxtCsllAliquota = ""
    TxtIrBaseCalculo = ""
    TxtDiferencaIr = ""
    TxtIrAdcionalCredito = ""
    TxtCsllBaseCalculo = ""
    TxtCsllAdcionalCredito = ""
    LblEmpresaDescricao.Caption = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
    '****************************************************************************************************************************
    '********************************************* IR ***************************************************************************
    '****************************************************************************************************************************
    ScrollIr = 0
    For A = 0 To 3
        TxtGridIr(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE ContIrDeducaoTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridContIrDeducao.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then
        SQL = "SELECT 1"
    Else
        SQL = "SELECT 1 FROM DUAL"
    End If
    TblGridContIrDeducao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridIr.DataSource = TblGridContIrDeducao
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '********************************************* CSLL *************************************************************************
    '****************************************************************************************************************************
    ScrollCsll = 0
    For A = 0 To 3
        TxtGridCsll(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE ContCsllDeducaoTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridContCsllDeducao.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then
        SQL = "SELECT 1"
    Else
        SQL = "SELECT 1 FROM DUAL"
    End If
    TblGridContCsllDeducao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridCsll.DataSource = TblGridContCsllDeducao
    '****************************************************************************************************************************
End Sub
Private Sub Botao_Gravar()
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If TxtRegistro = "" Then TxtRegistro.SetFocus: Exit Sub
    If TxtEmpresa = "" Then TxtEmpresa.SetFocus: Exit Sub
    If TxtData = "" Then TxtData.SetFocus: Exit Sub
    If TxtTipoMta = "" Then TxtTipoMta.SetFocus: Exit Sub
    If TxtIrAliquota = "" Then TxtIrAliquota.SetFocus: Exit Sub
    If TxtIrAdcionalTeto = "" Then TxtIrAdcionalTeto.SetFocus: Exit Sub
    If TxtCsllAliquota = "" Then TxtCsllAliquota.SetFocus: Exit Sub
   'If TxtIrBaseCalculo = "" Then TxtIrBaseCalculo.SetFocus: Exit Sub
   'If TxtDiferencaIr = "" Then TxtDiferencaIr.SetFocus: Exit Sub
   'If TxtIrAdcionalCredito = "" Then TxtIrAdcionalCredito.SetFocus: Exit Sub
   'If TxtCsllBaseCalculo = "" Then TxtCsllBaseCalculo.SetFocus: Exit Sub
   'If TxtCsllAdcionalCredito = "" Then TxtCsllAdcionalCredito.SetFocus: Exit Sub
    '****************************************************************************************************************************
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub PosicionarGrid()
    '****************************************************************************************************************************
    '********************************************* IR ***************************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollIr.Min = 0
    ScrollIr.Value = 0
    ScrollIr.Max = 0
    For A = 0 To 3
        TxtGridIr(A).Alignment = DBGridIr.Columns(A).Alignment
        TxtGridIr(A).Top = 0
        TxtGridIr(A).Left = PosL
        TxtGridIr(A).Width = DBGridIr.Columns(A).Width
        ScrollIr.Max = ScrollIr.Max + DBGridIr.Columns(A).Width
        PosL = PosL + DBGridIr.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraIrPrincipal.Caption = ""
    FraIr.Caption = ""
    FraIrBase.Caption = ""
    FraIrNavega.Caption = ""
    FraIrDados.Caption = ""
    FraIrBase.BorderStyle = 0
    FraIrNavega.BorderStyle = 0
    FraIrDados.BorderStyle = 0
    FraIrBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridIr.Left = 100
    DBGridIr.Top = 50
    DBGridIr.Height = 1500
    DBGridIr.Width = PosL
    '****************************************************************************************************************************
    FraIr.Left = 100
    FraIr.Top = 150
    FraIr.Height = 2800
    FraIr.Width = 10300
    '****************************************************************************************************************************
    FraIrBase.Left = 700
    FraIrBase.Top = 120
    FraIrBase.Height = 2100
    FraIrBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraIrNavega.Left = 0
    FraIrNavega.Top = 0
    FraIrNavega.Height = 1550
    FraIrNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraIrDados.Left = 0
    FraIrDados.Top = 1600
    FraIrDados.Height = 500
    FraIrDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraIrBotao.Left = 1000
    FraIrBotao.Top = 2300
    FraIrBotao.Height = 400
    FraIrBotao.Width = 1300
    '****************************************************************************************************************************
    CmdIrFirst.Left = 100
    CmdIrFirst.Top = 500
    CmdIrFirst.Height = 300
    CmdIrFirst.Width = 300
    '****************************************************************************************************************************
    CmdIrPrevious.Left = 100
    CmdIrPrevious.Top = 800
    CmdIrPrevious.Height = 300
    CmdIrPrevious.Width = 300
    '****************************************************************************************************************************
    CmdIrNext.Left = 100
    CmdIrNext.Top = 1100
    CmdIrNext.Height = 300
    CmdIrNext.Width = 300
    '****************************************************************************************************************************
    CmdIrLast.Left = 100
    CmdIrLast.Top = 1400
    CmdIrLast.Height = 300
    CmdIrLast.Width = 300
    '****************************************************************************************************************************
    CmdIrScroll.Left = 500
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '********************************************* CSLL *************************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollCsll.Min = 0
    ScrollCsll.Value = 0
    ScrollCsll.Max = 0
    For A = 0 To 3
        TxtGridCsll(A).Alignment = DBGridCsll.Columns(A).Alignment
        TxtGridCsll(A).Top = 0
        TxtGridCsll(A).Left = PosL
        TxtGridCsll(A).Width = DBGridCsll.Columns(A).Width
        ScrollCsll.Max = ScrollCsll.Max + DBGridCsll.Columns(A).Width
        PosL = PosL + DBGridCsll.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraCsllPrincipal.Caption = ""
    FraCsll.Caption = ""
    FraCsllBase.Caption = ""
    FraCsllNavega.Caption = ""
    FraCsllDados.Caption = ""
    FraCsllBase.BorderStyle = 0
    FraCsllNavega.BorderStyle = 0
    FraCsllDados.BorderStyle = 0
    FraCsllBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridCsll.Left = 100
    DBGridCsll.Top = 50
    DBGridCsll.Height = 1500
    DBGridCsll.Width = PosL
    '****************************************************************************************************************************
    FraCsll.Left = 100
    FraCsll.Top = 150
    FraCsll.Height = 2800
    FraCsll.Width = 10300
    '****************************************************************************************************************************
    FraCsllBase.Left = 700
    FraCsllBase.Top = 120
    FraCsllBase.Height = 2100
    FraCsllBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraCsllNavega.Left = 0
    FraCsllNavega.Top = 0
    FraCsllNavega.Height = 1550
    FraCsllNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraCsllDados.Left = 0
    FraCsllDados.Top = 1600
    FraCsllDados.Height = 500
    FraCsllDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraCsllBotao.Left = 1000
    FraCsllBotao.Top = 2300
    FraCsllBotao.Height = 400
    FraCsllBotao.Width = 1300
    '****************************************************************************************************************************
    CmdCsllFirst.Left = 100
    CmdCsllFirst.Top = 500
    CmdCsllFirst.Height = 300
    CmdCsllFirst.Width = 300
    '****************************************************************************************************************************
    CmdCsllPrevious.Left = 100
    CmdCsllPrevious.Top = 800
    CmdCsllPrevious.Height = 300
    CmdCsllPrevious.Width = 300
    '****************************************************************************************************************************
    CmdCsllNext.Left = 100
    CmdCsllNext.Top = 1100
    CmdCsllNext.Height = 300
    CmdCsllNext.Width = 300
    '****************************************************************************************************************************
    CmdCsllLast.Left = 100
    CmdCsllLast.Top = 1400
    CmdCsllLast.Height = 300
    CmdCsllLast.Width = 300
    '****************************************************************************************************************************
    CmdCsllScroll.Left = 500
    '****************************************************************************************************************************
End Sub
Private Sub ScrollIR_Change()
    '****************************************************************************************************************************
    '********************************************* IR ***************************************************************************
    '****************************************************************************************************************************
    FraIrNavega.Left = -ScrollIr.Value
    FraIrDados.Left = -ScrollIr.Value
End Sub
Private Sub ScrollCsll_Change()
    '****************************************************************************************************************************
    '********************************************* CSLL *************************************************************************
    '****************************************************************************************************************************
    FraCsllNavega.Left = -ScrollCsll.Value
    FraCsllDados.Left = -ScrollCsll.Value
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
   '*****************************************************************************************************************************
    If TlbOpcoes.Buttons(1).Enabled = True Then
       TabNavegacao.Tab = 0
       Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtRegistro = "" Then
       TabNavegacao.Tab = 0
       TxtRegistro.SetFocus
       Exit Sub
    End If
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraIrDados.Enabled = True
    Else
        FraIrDados.Enabled = False
    End If
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 1 Then
        If Opcao = "I" Or Opcao = "A" Then
            CmdIR_Click (0)
        Else
            CmdIr(0).SetFocus
        End If
    End If
   '*****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraCsllDados.Enabled = True
    Else
        FraCsllDados.Enabled = False
    End If
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 2 Then
        If Opcao = "I" Or Opcao = "A" Then
            CmdCsll_Click (0)
        Else
            CmdCsll(0).SetFocus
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
        '****************************************************************************************************************************
        CmdOkEfetivar.Visible = True
        '****************************************************************************************************************************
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
        '****************************************************************************************************************************
        CmdOkEfetivar.Visible = True
        '****************************************************************************************************************************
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
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "ContIrCsll.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de ContIrCsll"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridContIrCsll.Show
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
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Registro <> TxtRegistro Then
            SQL = "SELECT Registro FROM ContIrCsll WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblContIrCsll = AbreTabela.SqlSELECT(SQL)
            If Not (TblContIrCsll.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção"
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
    '--------------------------------------------------------------
    'Desmarcar para Manter os Dados na Inclusão
    'If Opcao <> "I" Then
    Limpa_Campos
    'End If
    '--------------------------------------------------------------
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
    TblContIrCsll.MoveFirst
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
    If TblContIrCsll.BOF Then Exit Sub
    TblContIrCsll.MovePrevious
    If TblContIrCsll.BOF Then Exit Sub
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
    If TblContIrCsll.EOF Then Exit Sub
    TblContIrCsll.MoveNext
    If TblContIrCsll.EOF Then Exit Sub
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
    TblContIrCsll.MoveLast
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
    Navega.SelStart = TblContIrCsll.AbsolutePosition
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
    TblContIrCsll.MoveFirst
    TblContIrCsll.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM ContIrCsll"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM ContIrCsll"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Registro"
    Set TblContIrCsll = AbreTabela.SqlSELECT(SQL)
    TblContIrCsll.MoveFirst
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
    SQL = "SELECT Count(*) FROM ContIrCsll"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM ContIrCsll"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblContIrCsll = AbreTabela.SqlSELECT(SQL)
    TblContIrCsll.MoveFirst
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
Private Sub TxtRegistro_DblClick()
    If Opcao = "E" Or Opcao = "A" Or Opcao = "V" Then
        SQL = " SELECT MAX(Registro)" + Chr(13)
        SQL = SQL + "  FROM ContIrCsll" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TxtRegistro = MNull(TblCons(0))
        End If
        Set TblCons = Nothing
        TxtRegistro.SelStart = 0
        TxtRegistro.SelLength = Len(TxtRegistro)
        TxtRegistro.BackColor = &H80000016
    End If
End Sub
Private Sub TxtRegistro_GotFocus()
    If Opcao = "" Then Exit Sub
    If Opcao = "I" Then
        If TxtRegistro = "" Then
           ' TxtRegistro = MFormat(MVal(PSqlMaxReg("ContIrCsll", "Registro", TblWorkEmp("Empresa")) + 1), "##########")
           ' TxtRegistro = TblWorkEmp("Empresa") + Mid(MFormat(TxtRegistro, "##########"), 3)
            TxtRegistro = PSqlRegSeq("ContIrCsll", TblWorkEmp("Empresa"), True)
            'TxtRegistro = PSqlCodDisp("ContIrCsll",10,TblWorkEmp("Empresa"))
            'TxtRegistro = PSqlCodDispPadrao("ContIrCsll",10,TblWorkEmp("Empresa"))
            TxtRegistro.Locked = True
        End If
    Else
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
        FrmGridContIrCsll.Show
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtRegistro = "" Then
            Limpa_Campos
            Ativa_Botao
            Exit Sub
        End If
        '   DescricaoRegistro
        '   DESREMARK QUANDO HOUVER GRID
        '   If Opcao = "A" Then
        '      CmdXXXXX(0).SetFocus '
        '      Exit Sub
        '   Else
        Sendkeys "{TAB}"
        Exit Sub
        '   End If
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
    SQL = "SELECT Registro FROM ContIrCsll WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblContIrCsll = AbreTabela.SqlSELECT(SQL)
    If Not (TblContIrCsll.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção"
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
            MsgBox "Não Cadastrado", vbInformation, "Atenção"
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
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
Private Sub TxtData_GotFocus()
    If TxtRegistro <> "" And (TxtData = "" Or Val(TxtData) = 0) Then
        TxtData = CStr(TblWorkEmp("Data"))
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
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
Private Sub TxtTipoMta_GotFocus()
    TxtTipoMta.SelStart = 0
    TxtTipoMta.SelLength = Len(TxtTipoMta)
    TxtTipoMta.BackColor = &H80000016
End Sub
Private Sub TxtTipoMta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTipoMta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If Not (KeyAscii = Asc("M") Or KeyAscii = Asc("T") Or KeyAscii = Asc("A")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipoMta_LostFocus()
    TxtTipoMta.BackColor = &H80000005
End Sub
Private Sub TxtIrAliquota_GotFocus()
    If TxtIrAliquota = "" Then TxtIrAliquota = "15,000"
    TxtIrAliquota.SelStart = 0
    TxtIrAliquota.SelLength = Len(TxtIrAliquota)
    TxtIrAliquota.BackColor = &H80000016
End Sub
Private Sub TxtIrAliquota_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIrAliquota_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIrAliquota_LostFocus()
    TxtIrAliquota.BackColor = &H80000005
    If Len(TxtIrAliquota) <> 0 Then
        TxtIrAliquota = MFormat(TxtIrAliquota, "999999#,###")
    End If
End Sub
Private Sub TxtIrAdcionalTeto_GotFocus()
    If TxtIrAdcionalTeto = "" Then TxtIrAdcionalTeto = "20000,00"
    TxtIrAdcionalTeto.SelStart = 0
    TxtIrAdcionalTeto.SelLength = Len(TxtIrAdcionalTeto)
    TxtIrAdcionalTeto.BackColor = &H80000016
End Sub
Private Sub TxtIrAdcionalTeto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIrAdcionalTeto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIrAdcionalTeto_LostFocus()
    TxtIrAdcionalTeto.BackColor = &H80000005
    If Len(TxtIrAdcionalTeto) <> 0 Then
        TxtIrAdcionalTeto = MFormat(TxtIrAdcionalTeto, "999999999999#,##")
        TxtIrAdcionalCredito.ToolTipText = "Calculo adicional acima de R$ " + Trim(TxtIrAdcionalTeto) + " , valor da diferença da base * 10%."
    End If
End Sub
Private Sub TxtCsllAliquota_GotFocus()
    If TxtCsllAliquota = "" Then TxtCsllAliquota = "9,000"
    TxtCsllAliquota.SelStart = 0
    TxtCsllAliquota.SelLength = Len(TxtCsllAliquota)
    TxtCsllAliquota.BackColor = &H80000016
End Sub
Private Sub TxtCsllAliquota_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCsllAliquota_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        CmdIr(0).SetFocus
        TabNavegacao.Tab = TabNavegacao.Tab + 1
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCsllAliquota_LostFocus()
    TxtCsllAliquota.BackColor = &H80000005
    If Len(TxtCsllAliquota) <> 0 Then
        TxtCsllAliquota = MFormat(TxtCsllAliquota, "999999#,###")
    End If
End Sub
Private Sub TxtIrBaseCalculo_GotFocus()
    TxtIrBaseCalculo.SelStart = 0
    TxtIrBaseCalculo.SelLength = Len(TxtIrBaseCalculo)
    TxtIrBaseCalculo.BackColor = &H80000016
End Sub
Private Sub TxtIrBaseCalculo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIrBaseCalculo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIrBaseCalculo_LostFocus()
    TxtIrBaseCalculo.BackColor = &H80000005
    If Len(TxtIrBaseCalculo) <> 0 Then
        TxtIrBaseCalculo = MFormat(TxtIrBaseCalculo, "999999999999#,##")
        If MVal(TxtIrBaseCalculo) > MVal(TxtIrAdcionalTeto) Then
            TxtIrAdcionalCredito = PFormat((MVal(TxtIrBaseCalculo) - MVal(TxtIrAdcionalTeto)) * 10 / 100, "999999999999#,##")
            TxtIrAdcionalCredito.ToolTipText = "Calculo adicional acima de R$ " + Trim(TxtIrAdcionalTeto) + " , valor da diferença da base * 10%."
        Else
            TxtIrAdcionalCredito = PFormat(0, "999999999999#,##")
        End If
    End If
End Sub
Private Sub TxtDiferencaIr_GotFocus()
    TxtDiferencaIr.SelStart = 0
    TxtDiferencaIr.SelLength = Len(TxtDiferencaIr)
    TxtDiferencaIr.BackColor = &H80000016
End Sub
Private Sub TxtDiferencaIr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDiferencaIr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDiferencaIr_LostFocus()
    TxtDiferencaIr.BackColor = &H80000005
    If Len(TxtDiferencaIr) <> 0 Then
        TxtDiferencaIr = MFormat(TxtDiferencaIr, "999999999999#,##")
    End If
End Sub
Private Sub TxtIrAdcionalCredito_GotFocus()
    TxtIrAdcionalCredito.SelStart = 0
    TxtIrAdcionalCredito.SelLength = Len(TxtIrAdcionalCredito)
    TxtIrAdcionalCredito.BackColor = &H80000016
End Sub
Private Sub TxtIrAdcionalCredito_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIrAdcionalCredito_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIrAdcionalCredito_LostFocus()
    TxtIrAdcionalCredito.BackColor = &H80000005
    If Len(TxtIrAdcionalCredito) <> 0 Then
        TxtIrAdcionalCredito = MFormat(TxtIrAdcionalCredito, "999999999999#,##")
    End If
End Sub
Private Sub TxtCsllBaseCalculo_GotFocus()
    TxtCsllBaseCalculo.SelStart = 0
    TxtCsllBaseCalculo.SelLength = Len(TxtCsllBaseCalculo)
    TxtCsllBaseCalculo.BackColor = &H80000016
End Sub
Private Sub TxtCsllBaseCalculo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCsllBaseCalculo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCsllBaseCalculo_LostFocus()
    TxtCsllBaseCalculo.BackColor = &H80000005
    If Len(TxtCsllBaseCalculo) <> 0 Then
        TxtCsllBaseCalculo = MFormat(TxtCsllBaseCalculo, "999999999999#,##")
    End If
End Sub
Private Sub TxtCsllAdcionalCredito_GotFocus()
    TxtCsllAdcionalCredito.SelStart = 0
    TxtCsllAdcionalCredito.SelLength = Len(TxtCsllAdcionalCredito)
    TxtCsllAdcionalCredito.BackColor = &H80000016
End Sub
Private Sub TxtCsllAdcionalCredito_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCsllAdcionalCredito_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCsllAdcionalCredito_LostFocus()
    TxtCsllAdcionalCredito.BackColor = &H80000005
    If Len(TxtCsllAdcionalCredito) <> 0 Then
        TxtCsllAdcionalCredito = MFormat(TxtCsllAdcionalCredito, "999999999999#,##")
    End If
End Sub
'********************************************************************************************************************************
'************************************************* IR ***************************************************************************
'********************************************************************************************************************************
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
    If ColunaIRSel = "" Then ColunaIRSel = "Sequencia"
    If Index = 3 Then
        '************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " ContIrDeducaoTmp.Sequencia , " + Chr(13)
        SQL = SQL + " ContIrDeducaoTmp.Redutor     " + Chr(13)
        SQL = SQL + " FROM  ContIrDeducaoTmp       " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Valor = CarregaValor(TblCons("Redutor"))
                SQL = " UPDATE ContIrDeducaoTmp SET" + Chr(13)
                SQL = SQL + " Valor = " + MSqlNum(Valor) + Chr(13)
                SQL = SQL + " WHERE Sequencia = " + MSqlStr(TblCons("Sequencia")) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        Screen.MousePointer = 0
        '************************************************************************************************************************
        GoTo 1000
    End If
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " ContIrDeducaoTmp.Sequencia As " + DBGridIr.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " ContIrDeducaoTmp.Redutor As " + DBGridIr.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " ContPlano.Descricao||' '||ContPlano.Classificacao||' ['||ContPlano.Elementar||']' As " + DBGridIr.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " ContIrDeducaoTmp.Valor As " + DBGridIr.Columns(3).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  ContIrDeducaoTmp," + Chr(13)
        SQL = SQL + "       ContPlano" + Chr(13)
        SQL = SQL + " WHERE ContIrDeducaoTmp.Redutor = ContPlano.Redutor " + Chr(13)
        SQL = SQL + " AND   ContPlano.Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
        '************************************************************************************************************************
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
            SQL = SQL + " ORDER BY " + ColClass + ",ContIrDeducaoTmp.Sequencia"
        Else
            SQL = SQL + " ORDER BY ContIrDeducaoTmp.Sequencia"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridContIrDeducao.Close
        On Error GoTo 0
        TblGridContIrDeducao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridIr.DataSource = TblGridContIrDeducao
        If Not (TblGridContIrDeducao.EOF) Then TblGridContIrDeducao.MoveFirst
        '************************************************************************************************************************
        CmdIRDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridIr(0) = "" Then
        TxtGridIr(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para as Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção"
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtGridIr(0) = "" Then TxtGridIr(0).SetFocus: Exit Sub
    If TxtGridIr(1) = "" Then TxtGridIr(1).SetFocus: Exit Sub
    If TxtGridIr(2) = "" Then TxtGridIr(2).SetFocus: Exit Sub
   'If TxtGridIr(3) = "" Then TxtGridIr(3).SetFocus: Exit Sub
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE ContIrDeducaoTmp " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Sequencia = " + MSqlStr(TxtGridIr(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO ContIrDeducaoTmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "Redutor" + ", " + Chr(13)
        SQL = SQL + "Valor" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridIr(0)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridIr(1)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridIr(3)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
1000
    '****************************************************************************************************************************
    DisplayIR
    '****************************************************************************************************************************
    For A = 0 To 3
        TxtGridIr(A) = ""
    Next A
    TxtGridIr(0).SetFocus
End Sub
Private Sub DisplayIR()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " ContIrDeducaoTmp.Sequencia As " + DBGridIr.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " ContIrDeducaoTmp.Redutor As " + DBGridIr.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " ContPlano.Descricao||' '||ContPlano.Classificacao||' ['||ContPlano.Elementar||']' As " + DBGridIr.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " ContIrDeducaoTmp.Valor As " + DBGridIr.Columns(3).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  ContIrDeducaoTmp," + Chr(13)
    SQL = SQL + "       ContPlano" + Chr(13)
    SQL = SQL + " WHERE ContIrDeducaoTmp.Redutor = ContPlano.Redutor " + Chr(13)
    SQL = SQL + " AND   ContPlano.Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
    SQL = SQL + " ORDER BY ContIrDeducaoTmp.Sequencia"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridContIrDeducao.Close
    On Error GoTo 0
    TblGridContIrDeducao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridIr.DataSource = TblGridContIrDeducao
    If Not (TblGridContIrDeducao.EOF) Then TblGridContIrDeducao.MoveLast
    '****************************************************************************************************************************
    CmdIrScroll.Min = 1
    If TblGridContIrDeducao.RecordCount > 2 Then
        CmdIrScroll.Max = TblGridContIrDeducao.RecordCount
    Else
        CmdIrScroll.Max = 2
    End If
    CmdIrScroll.Value = CmdIrScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdIRFirst_Click()
    On Error Resume Next
    If Not (TblGridContIrDeducao.EOF) Then TblGridContIrDeducao.MoveFirst
    CmdIrFirst.SetFocus
    '****************************************************************************************************************************
    CmdIrScroll.Min = 1
    CmdIrScroll.Value = 1
    CmdIRDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdIRPrevious_Click()
    On Error Resume Next
    If Not TblGridContIrDeducao.BOF Then TblGridContIrDeducao.MovePrevious
    If DBGridIr.Row < 0 Then TblGridContIrDeducao.MoveFirst
    CmdIrPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdIrScroll.Value > CmdIrScroll.Min Then CmdIrScroll.Value = CmdIrScroll.Value - 1
    CmdIRDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdIRNext_Click()
    On Error Resume Next
    If Not TblGridContIrDeducao.EOF Then TblGridContIrDeducao.MoveNext
    If DBGridIr.Row < 0 Then TblGridContIrDeducao.MoveLast
    CmdIrNext.SetFocus
    '****************************************************************************************************************************
    If CmdIrScroll.Value < CmdIrScroll.Max Then CmdIrScroll.Value = CmdIrScroll.Value + 1
    CmdIRDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdIRLast_Click()
    On Error Resume Next
    If Not (TblGridContIrDeducao.EOF) Then TblGridContIrDeducao.MoveLast
    CmdIrLast.SetFocus
    '****************************************************************************************************************************
    CmdIrScroll.Min = 1
    CmdIrScroll.Value = CmdIrScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdIRScroll_Scroll()
    On Error Resume Next
    If Not (TblGridContIrDeducao.EOF) Then TblGridContIrDeducao.MoveFirst
    For A = 1 To CmdIrScroll.Value - 1
        If Not TblGridContIrDeducao.EOF Then TblGridContIrDeducao.MoveNext
    Next A
    If DBGridIr.Row < 0 Then TblGridContIrDeducao.MoveLast
    CmdIRDisp
End Sub
Private Sub CmdIRDisp()
    On Error Resume Next
    ColunaIRSel = DBGridIr.Columns(DBGridIr.SelStartCol).DataField
    CmdIr(2).ToolTipText = "Classificar por " + ColunaIRSel
    On Error Resume Next
    For A = 0 To 3
        TxtGridIr(A) = DBGridIr.Columns(A)
    Next A
End Sub
Private Sub DBGridIR_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaIRSel = DBGridIr.Columns(DBGridIr.SelStartCol).DataField
    CmdIr(2).ToolTipText = "Classificar por " + ColunaIRSel
    On Error Resume Next
    For A = 0 To 3
        TxtGridIr(A) = DBGridIr.Columns(A)
    Next A
    TxtGridIr(0).SetFocus
End Sub
Private Sub TxtGridIR_GotFocus(Index As Integer)
    If Index = 0 Then
        TxtGridIr(0).ToolTipText = "Sequencial automático - Branquear para sair"
        If (TxtGridIr(Index) = "" Or Val(TxtGridIr(Index)) = 0) Then
            SQL = "SELECT Max(Sequencia) FROM ContIrDeducaoTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons(0)) Then
                Sequencial = 1
            Else
                Sequencial = TblCons(0) + 1
            End If
            Set TblCons = Nothing
            TxtGridIr(0) = MFormat(Sequencial, "###")
            '********************************************************************************************************************
            SQL = "SELECT Max(Sequencia) FROM ContIrDeducaoTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblCons(0))) Then
                If Sequencia < TblCons(0) + 1 Then
                    Sequencia = TblCons(0) + 1
                    TxtGridIr(0) = MFormat(Sequencial, "###")
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
    '****************************************************************************************************************************
    If Index = 1 Then
        MensStatusBar "[F1]-Grid"
    End If
    '****************************************************************************************************************************
    TxtGridIr(Index).SelStart = 0
    TxtGridIr(Index).SelLength = Len(TxtGridIr(Index))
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
    If Index = 1 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridIr(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridIr(Index)
            FrmGridContPlano.Show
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridIr(0) = "" Then TabNavegacao.Tab = TabNavegacao.Tab + 1: CmdCsll(0).SetFocus: Exit Sub
        If Index = 1 Then
            CmdIr(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 0 Then
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
    If Index = 1 Then
        If KeyAscii = Asc("-") Then Exit Sub
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
    If Index = 3 Then
        If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
        If KeyAscii = Asc(",") Then Exit Sub
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridIR_LostFocus(Index As Integer)
    Dim Masc(3) As String
    Masc(0) = "###"                     'Sequencia
    Masc(1) = "#####-#"                 'Redutor
    Masc(2) = ""                        'Descricao
    Masc(3) = "99999999#,##"            'Valor
    TxtGridIr(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridIr(0) = "" And FocoPoint = False Then
        For A = 0 To 3
            TxtGridIr(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridIr(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridIr(Index): Mascara: TxtGridIr(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " ContIrDeducaoTmp.Sequencia As " + DBGridIr.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " ContIrDeducaoTmp.Redutor As " + DBGridIr.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " ContPlano.Descricao||' '||ContPlano.Classificacao||' ['||ContPlano.Elementar||']' As " + DBGridIr.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " ContIrDeducaoTmp.Valor As " + DBGridIr.Columns(3).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  ContIrDeducaoTmp," + Chr(13)
            SQL = SQL + "       ContPlano" + Chr(13)
            SQL = SQL + " WHERE ContIrDeducaoTmp.Redutor = ContPlano.Redutor " + Chr(13)
            SQL = SQL + " AND   ContPlano.Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
            SQL = SQL + " AND   ContIrDeducaoTmp.Sequencia = " + MSqlStr(TxtGridIr(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 3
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
            End If
            Set TblCons = Nothing
        End If
        If Index = 1 Then
            SQL = "SELECT Classificacao,Descricao,Elementar FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE Redutor = " + MSqlStr(TxtGridIr(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                 MsgBox "Não Cadastrado", vbInformation, "Atenção"
                 TxtGridIr(Index).SetFocus
                 Set TblCons = Nothing
                 Exit Sub
            Else
                TxtGridIr(Index + 1) = TblCons("Descricao") + " " + TblCons("Classificacao") + " [" + TblCons("Elementar") + "]"
                Set TblCons = Nothing
                TxtGridIr(Index + 2) = PFormat(CarregaValor(TxtGridIr(Index)), "999999999#,##")
            End If
        End If
    End If
End Sub
'********************************************************************************************************************************
Private Function CarregaValor(ByVal Redutor As String) As Double
    If TxtTipoMta = "M" Then DtMin = Format(TxtData, "YYMM"): DtMax = Format(TxtData, "YYMM")
    If TxtTipoMta = "T" And (Format(TxtData, "MM") = "01" Or Format(TxtData, "MM") = "02" Or Format(TxtData, "MM") = "03") Then DtMin = Format(TxtData, "YY") + "01": DtMax = Format(TxtData, "YY") + "03"
    If TxtTipoMta = "T" And (Format(TxtData, "MM") = "04" Or Format(TxtData, "MM") = "05" Or Format(TxtData, "MM") = "06") Then DtMin = Format(TxtData, "YY") + "04": DtMax = Format(TxtData, "YY") + "06"
    If TxtTipoMta = "T" And (Format(TxtData, "MM") = "07" Or Format(TxtData, "MM") = "08" Or Format(TxtData, "MM") = "09") Then DtMin = Format(TxtData, "YY") + "07": DtMax = Format(TxtData, "YY") + "09"
    If TxtTipoMta = "T" And (Format(TxtData, "MM") = "10" Or Format(TxtData, "MM") = "11" Or Format(TxtData, "MM") = "12") Then DtMin = Format(TxtData, "YY") + "10": DtMax = Format(TxtData, "YY") + "12"
    If TxtTipoMta = "A" Then DtMin = Format(TxtData, "YY") + "01": DtMax = Format(TxtData, "YY") + "12"
    '****************************************************************************************************************************
    SQL = "SELECT Classificacao FROM ContPlano " + Chr(13)
    SQL = SQL + " WHERE Redutor = " + MSqlStr(Redutor)
    Set TblConsCarregaVlr = AbreTabela.SqlSELECT(SQL)
    Classificacao = TblConsCarregaVlr("Classificacao")
    Set TblConsCarregaVlr = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT SUM(Debito),SUM(Credito) FROM ContPlanoSaldo " + Chr(13)
    SQL = SQL + " WHERE SUBSTR(Classificacao,1," + CStr(Len(Classificacao)) + ") = " + MSqlStr(Classificacao) + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("E") + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
    SQL = SQL + " AND   SUBSTR(MesAno,3,2)||SUBSTR(MesAno,1,2) " + MSqlStrBt(DtMin, DtMax)
    Set TblConsCarregaVlr = AbreTabela.SqlSELECT(SQL)
    CarregaValor = MVal(TblConsCarregaVlr(1)) - MVal(TblConsCarregaVlr(0))
    Set TblConsCarregaVlr = Nothing
End Function
'********************************************************************************************************************************
'************************************************* CSLL *************************************************************************
'********************************************************************************************************************************
Private Sub CmdCsll_GotFocus(Index As Integer)
    ScrollCsll.Value = 0
    FraCsllNavega.Left = 0
End Sub
Private Sub CmdCsll_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdCsll_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdCsll(Index).SetFocus
End Sub
Private Sub CmdCsll_Click(Index As Integer)
    If TxtRegistro = "" Then Exit Sub
    If ColunaCsllSel = "" Then ColunaCsllSel = "Sequencia"
    If Index = 3 Then
        '************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " ContCsllDeducaoTmp.Sequencia , " + Chr(13)
        SQL = SQL + " ContCsllDeducaoTmp.Redutor     " + Chr(13)
        SQL = SQL + " FROM  ContCsllDeducaoTmp       " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Valor = CarregaValor(TblCons("Redutor"))
                SQL = " UPDATE ContCsllDeducaoTmp SET" + Chr(13)
                SQL = SQL + " Valor = " + MSqlNum(Valor) + Chr(13)
                SQL = SQL + " WHERE Sequencia = " + MSqlStr(TblCons("Sequencia")) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        Screen.MousePointer = 0
        '************************************************************************************************************************
        GoTo 1000
    End If
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " ContCsllDeducaoTmp.Sequencia As " + DBGridCsll.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " ContCsllDeducaoTmp.Redutor As " + DBGridCsll.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " ContPlano.Descricao||' '||ContPlano.Classificacao||' ['||ContPlano.Elementar||']' As " + DBGridCsll.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " ContCsllDeducaoTmp.Valor As " + DBGridCsll.Columns(3).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  ContCsllDeducaoTmp," + Chr(13)
        SQL = SQL + "       ContPlano" + Chr(13)
        SQL = SQL + " WHERE ContCsllDeducaoTmp.Redutor = ContPlano.Redutor " + Chr(13)
        SQL = SQL + " AND   ContPlano.Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
        '************************************************************************************************************************
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaCsllSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaCsllSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",ContCsllDeducaoTmp.Sequencia"
        Else
            SQL = SQL + " ORDER BY ContCsllDeducaoTmp.Sequencia"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridContCsllDeducao.Close
        On Error GoTo 0
        TblGridContCsllDeducao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridCsll.DataSource = TblGridContCsllDeducao
        If Not (TblGridContCsllDeducao.EOF) Then TblGridContCsllDeducao.MoveFirst
        '************************************************************************************************************************
        CmdCsllDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridCsll(0) = "" Then
        TxtGridCsll(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para as Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção"
        Exit Sub
    End If
    '****************************************************************************************************************************
    'CAMPOOBRIGATORIO
    '****************************************************************************************************************************
    If TxtGridCsll(0) = "" Then TxtGridCsll(0).SetFocus: Exit Sub
    If TxtGridCsll(1) = "" Then TxtGridCsll(1).SetFocus: Exit Sub
    If TxtGridCsll(2) = "" Then TxtGridCsll(2).SetFocus: Exit Sub
   'If TxtGridCsll(3) = "" Then TxtGridCsll(3).SetFocus: Exit Sub
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE ContCsllDeducaoTmp " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Sequencia = " + MSqlStr(TxtGridCsll(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO ContCsllDeducaoTmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "Redutor" + ", " + Chr(13)
        SQL = SQL + "Valor" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridCsll(0)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridCsll(1)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCsll(3)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
1000
    '****************************************************************************************************************************
    DisplayCsll
    '****************************************************************************************************************************
    For A = 0 To 3
        TxtGridCsll(A) = ""
    Next A
    TxtGridCsll(0).SetFocus
End Sub
Private Sub DisplayCsll()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " ContCsllDeducaoTmp.Sequencia As " + DBGridCsll.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " ContCsllDeducaoTmp.Redutor As " + DBGridCsll.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " ContPlano.Descricao||' '||ContPlano.Classificacao||' ['||ContPlano.Elementar||']' As " + DBGridCsll.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " ContCsllDeducaoTmp.Valor As " + DBGridCsll.Columns(3).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  ContCsllDeducaoTmp," + Chr(13)
    SQL = SQL + "       ContPlano" + Chr(13)
    SQL = SQL + " WHERE ContCsllDeducaoTmp.Redutor = ContPlano.Redutor " + Chr(13)
    SQL = SQL + " AND   ContPlano.Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
    SQL = SQL + " ORDER BY ContCsllDeducaoTmp.Sequencia"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridContCsllDeducao.Close
    On Error GoTo 0
    TblGridContCsllDeducao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridCsll.DataSource = TblGridContCsllDeducao
    If Not (TblGridContCsllDeducao.EOF) Then TblGridContCsllDeducao.MoveLast
    '****************************************************************************************************************************
    CmdCsllScroll.Min = 1
    If TblGridContCsllDeducao.RecordCount > 2 Then
        CmdCsllScroll.Max = TblGridContCsllDeducao.RecordCount
    Else
        CmdCsllScroll.Max = 2
    End If
    CmdCsllScroll.Value = CmdCsllScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdCsllFirst_Click()
    On Error Resume Next
    If Not (TblGridContCsllDeducao.EOF) Then TblGridContCsllDeducao.MoveFirst
    CmdCsllFirst.SetFocus
    '****************************************************************************************************************************
    CmdCsllScroll.Min = 1
    CmdCsllScroll.Value = 1
    CmdCsllDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdCsllPrevious_Click()
    On Error Resume Next
    If Not TblGridContCsllDeducao.BOF Then TblGridContCsllDeducao.MovePrevious
    If DBGridCsll.Row < 0 Then TblGridContCsllDeducao.MoveFirst
    CmdCsllPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdCsllScroll.Value > CmdCsllScroll.Min Then CmdCsllScroll.Value = CmdCsllScroll.Value - 1
    CmdCsllDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdCsllNext_Click()
    On Error Resume Next
    If Not TblGridContCsllDeducao.EOF Then TblGridContCsllDeducao.MoveNext
    If DBGridCsll.Row < 0 Then TblGridContCsllDeducao.MoveLast
    CmdCsllNext.SetFocus
    '****************************************************************************************************************************
    If CmdCsllScroll.Value < CmdCsllScroll.Max Then CmdCsllScroll.Value = CmdCsllScroll.Value + 1
    CmdCsllDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdCsllLast_Click()
    On Error Resume Next
    If Not (TblGridContCsllDeducao.EOF) Then TblGridContCsllDeducao.MoveLast
    CmdCsllLast.SetFocus
    '****************************************************************************************************************************
    CmdCsllScroll.Min = 1
    CmdCsllScroll.Value = CmdCsllScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdCsllScroll_Scroll()
    On Error Resume Next
    If Not (TblGridContCsllDeducao.EOF) Then TblGridContCsllDeducao.MoveFirst
    For A = 1 To CmdCsllScroll.Value - 1
        If Not TblGridContCsllDeducao.EOF Then TblGridContCsllDeducao.MoveNext
    Next A
    If DBGridCsll.Row < 0 Then TblGridContCsllDeducao.MoveLast
    CmdCsllDisp
End Sub
Private Sub CmdCsllDisp()
    On Error Resume Next
    ColunaCsllSel = DBGridCsll.Columns(DBGridCsll.SelStartCol).DataField
    CmdCsll(2).ToolTipText = "Classificar por " + ColunaCsllSel
    On Error Resume Next
    For A = 0 To 3
        TxtGridCsll(A) = DBGridCsll.Columns(A)
    Next A
End Sub
Private Sub DBGridCsll_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaCsllSel = DBGridCsll.Columns(DBGridCsll.SelStartCol).DataField
    CmdCsll(2).ToolTipText = "Classificar por " + ColunaCsllSel
    On Error Resume Next
    For A = 0 To 3
        TxtGridCsll(A) = DBGridCsll.Columns(A)
    Next A
    TxtGridCsll(0).SetFocus
End Sub
Private Sub TxtGridCsll_GotFocus(Index As Integer)
    If Index = 0 Then
        TxtGridCsll(0).ToolTipText = "Sequencial automático - Branquear para sair"
        If (TxtGridCsll(Index) = "" Or Val(TxtGridCsll(Index)) = 0) Then
            SQL = "SELECT Max(Sequencia) FROM ContCsllDeducaoTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons(0)) Then
                Sequencial = 1
            Else
                Sequencial = TblCons(0) + 1
            End If
            Set TblCons = Nothing
            TxtGridCsll(0) = MFormat(Sequencial, "###")
            '********************************************************************************************************************
            SQL = "SELECT Max(Sequencia) FROM ContCsllDeducaoTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblCons(0))) Then
                If Sequencia < TblCons(0) + 1 Then
                    Sequencia = TblCons(0) + 1
                    TxtGridCsll(0) = MFormat(Sequencial, "###")
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
    '****************************************************************************************************************************
    If Index = 1 Then
        MensStatusBar "[F1]-Grid"
    End If
    '****************************************************************************************************************************
    TxtGridCsll(Index).SelStart = 0
    TxtGridCsll(Index).SelLength = Len(TxtGridCsll(Index))
    TxtGridCsll(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridCsll(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollCsll.Value = ScrollPosicao
    FraCsllNavega.Left = -ScrollCsll.Value
End Sub
Private Sub TxtGridCsll_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 1 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridCsll(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridCsll(Index)
            FrmGridContPlano.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridCsll_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridIr(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 1 Then
            CmdCsll(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 0 Then
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
    If Index = 1 Then
        If KeyAscii = Asc("-") Then Exit Sub
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
    If Index = 3 Then
        If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
        If KeyAscii = Asc(",") Then Exit Sub
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridCsll_LostFocus(Index As Integer)
    Dim Masc(3) As String
    Masc(0) = "###"                     'Sequencia
    Masc(1) = "#####-#"                 'Redutor
    Masc(2) = ""                        'Descricao
    Masc(3) = "99999999#,##"            'Valor
    TxtGridCsll(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridCsll(0) = "" And FocoPoint = False Then
        For A = 0 To 3
            TxtGridCsll(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridCsll(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridCsll(Index): Mascara: TxtGridCsll(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " ContCsllDeducaoTmp.Sequencia As " + DBGridCsll.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " ContCsllDeducaoTmp.Redutor As " + DBGridCsll.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " ContPlano.Descricao||' '||ContPlano.Classificacao||' ['||ContPlano.Elementar||']' As " + DBGridCsll.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " ContCsllDeducaoTmp.Valor As " + DBGridCsll.Columns(3).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  ContCsllDeducaoTmp," + Chr(13)
            SQL = SQL + "       ContPlano" + Chr(13)
            SQL = SQL + " WHERE ContCsllDeducaoTmp.Redutor = ContPlano.Redutor " + Chr(13)
            SQL = SQL + " AND   ContPlano.Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
            SQL = SQL + " AND   ContCsllDeducaoTmp.Sequencia = " + MSqlStr(TxtGridCsll(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 3
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridCsll(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridCsll(A): Mascara: TxtGridCsll(A) = MascRet
                        End If
                    Else
                        TxtGridCsll(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
        If Index = 1 Then
            SQL = "SELECT Classificacao,Descricao,Elementar FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE Redutor = " + MSqlStr(TxtGridCsll(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                 MsgBox "Não Cadastrado", vbInformation, "Atenção"
                 TxtGridCsll(Index).SetFocus
                 Set TblCons = Nothing
                 Exit Sub
            Else
                TxtGridCsll(Index + 1) = TblCons("Descricao") + " " + TblCons("Classificacao") + " [" + TblCons("Elementar") + "]"
                Set TblCons = Nothing
                TxtGridCsll(Index + 2) = PFormat(CarregaValor(TxtGridCsll(Index)), "999999999#,##")
            End If
        End If
    End If
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdImpOK_Click()
    Dim TetoIr As Double
    Dim Base As Double
    Dim Imposto As Double
    Dim Pagar As Double
    Dim Diferenca As Double
    Dim Deducoes As Double
    Dim Total As Double
    '*****************************************************************************************************************************
    If TxtRegistro = "" Then Exit Sub
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContIrDeducaoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContIrDeducaoRel AS " + Chr(13)
    SQL = SQL + " SELECT * FROM ContIrDeducaoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
        SQL = " ALTER TABLE " + "T" + UsuarioCodigo + "_ContIrDeducaoRel ADD  Empresa VARCHAR(2) " + Chr(13)
    Else
        SQL = " ALTER TABLE " + "T" + UsuarioCodigo + "_ContIrDeducaoRel ADD (Empresa VARCHAR2(2)) " + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContIrDeducaoRel SET Empresa = " + MSqlStr(TxtEmpresa)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContIrRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContIrRel" + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + " Registro    VARCHAR2(10) ," + Chr(13)
    SQL = SQL + " BaseCalculo NUMBER (16,4)," + Chr(13)
    SQL = SQL + " Aliquota    NUMBER (10,3)," + Chr(13)
    SQL = SQL + " Imposto     NUMBER (16,4)," + Chr(13)
    SQL = SQL + " Adcional    NUMBER (16,4)," + Chr(13)
    SQL = SQL + " Diferenca   NUMBER (16,4)," + Chr(13)
    SQL = SQL + " Deducoes    NUMBER (16,4)," + Chr(13)
    SQL = SQL + " Pagar       NUMBER (16,4) " + Chr(13)
    SQL = SQL + " )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    TetoIr = MVal(TxtIrAdcionalTeto)
    If MVal(TxtIrBaseCalculo) > TetoIr Then
       Base = MVal(TxtIrBaseCalculo) - TetoIr
    Else
       Base = 0
    End If
    Imposto = Round(MVal(TxtIrBaseCalculo) * MVal(TxtIrAliquota) / 100, 2)
    '****************************************************************************************************************************
    SQL = "SELECT SUM(Valor)" + Chr(13)
    SQL = SQL + " FROM  ContIrDeducaoTmp" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Deducoes = MVal(TblCons(0))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Pagar = Imposto + MVal(TxtIrAdcionalCredito) - MVal(TxtDiferencaIr) - Deducoes
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContIrRel" + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + " Registro    ," + Chr(13)
    SQL = SQL + " BaseCalculo ," + Chr(13)
    SQL = SQL + " Aliquota    ," + Chr(13)
    SQL = SQL + " Imposto     ," + Chr(13)
    SQL = SQL + " Adcional    ," + Chr(13)
    SQL = SQL + " Diferenca   ," + Chr(13)
    SQL = SQL + " Deducoes    ," + Chr(13)
    SQL = SQL + " Pagar        " + Chr(13)
    SQL = SQL + " )" + Chr(13)
    SQL = SQL + " VALUES" + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + "  " + MSqlStr(TxtRegistro) + " ," + Chr(13)
    SQL = SQL + "  " + MSqlNum(TxtIrBaseCalculo) + " ," + Chr(13)
    SQL = SQL + "  " + MSqlNum(TxtIrAliquota) + " ," + Chr(13)
    SQL = SQL + "  " + MSqlNum(Imposto) + " ," + Chr(13)
    SQL = SQL + "  " + MSqlNum(TxtIrAdcionalCredito) + " ," + Chr(13)
    SQL = SQL + "  " + MSqlNum(TxtDiferencaIr) + " ," + Chr(13)
    SQL = SQL + "  " + MSqlNum(Deducoes) + " ," + Chr(13)
    SQL = SQL + "  " + MSqlNum(Pagar) + "  " + Chr(13)
    SQL = SQL + " )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio...": DoEvents
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = "Demonstrativo IR"
    '****************************************************************************************************************************
    Rpt = "ContIr.rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContIr.rpt") Then
        '************************************************************************************************************************
        SQL_ContIr
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContCsllDeducaoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContCsllDeducaoRel AS " + Chr(13)
    SQL = SQL + " SELECT * FROM ContCsllDeducaoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " ALTER TABLE " + "T" + UsuarioCodigo + "_ContCsllDeducaoRel ADD (Empresa VARCHAR2(2)) " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContCsllDeducaoRel SET Empresa = " + MSqlStr(TxtEmpresa)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContCsllRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContCsllRel" + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + " Registro    VARCHAR2(10) ," + Chr(13)
    SQL = SQL + " BaseCalculo NUMBER (16,4)," + Chr(13)
    SQL = SQL + " Aliquota    NUMBER (10,3)," + Chr(13)
    SQL = SQL + " Imposto     NUMBER (16,4)," + Chr(13)
    SQL = SQL + " Adicao      NUMBER (16,4)," + Chr(13)
    SQL = SQL + " Total       NUMBER (16,4)," + Chr(13)
    SQL = SQL + " Deducoes    NUMBER (16,4)," + Chr(13)
    SQL = SQL + " Pagar       NUMBER (16,4) " + Chr(13)
    SQL = SQL + " )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Imposto = Round(MVal(TxtCsllBaseCalculo) * MVal(TxtCsllAliquota) / 100, 2)
    '****************************************************************************************************************************
    Total = Imposto + MVal(TxtCsllAdcionalCredito)
    '****************************************************************************************************************************
    SQL = "SELECT SUM(Valor)" + Chr(13)
    SQL = SQL + " FROM  ContCsllDeducaoTmp" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Deducoes = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Pagar = Total - MVal(TxtDiferencaCsll) - Deducoes
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContCsllRel" + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + " Registro    ," + Chr(13)
    SQL = SQL + " BaseCalculo ," + Chr(13)
    SQL = SQL + " Aliquota    ," + Chr(13)
    SQL = SQL + " Imposto     ," + Chr(13)
    SQL = SQL + " Adicao      ," + Chr(13)
    SQL = SQL + " Total       ," + Chr(13)
    SQL = SQL + " Deducoes    ," + Chr(13)
    SQL = SQL + " Pagar        " + Chr(13)
    SQL = SQL + " )" + Chr(13)
    SQL = SQL + " VALUES" + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + "  " + MSqlStr(TxtRegistro) + " ," + Chr(13)
    SQL = SQL + "  " + MSqlNum(TxtCsllBaseCalculo) + " ," + Chr(13)
    SQL = SQL + "  " + MSqlNum(TxtCsllAliquota) + " ," + Chr(13)
    SQL = SQL + "  " + MSqlNum(Imposto) + " ," + Chr(13)
    SQL = SQL + "  " + MSqlNum(TxtCsllAdcionalCredito) + " ," + Chr(13)
    SQL = SQL + "  " + MSqlNum(Total) + " ," + Chr(13)
    SQL = SQL + "  " + MSqlNum(Deducoes) + " ," + Chr(13)
    SQL = SQL + "  " + MSqlNum(Pagar) + "  " + Chr(13)
    SQL = SQL + " )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio...": DoEvents
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = "Demonstrativo CSLL"
    '****************************************************************************************************************************
    Rpt = "ContCsll.rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContCsll.rpt") Then
        '************************************************************************************************************************
        SQL_ContCsll
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub SQL_ContIr()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " ContIrRel.BaseCalculo," + Chr(13)
    SQL = SQL + " ContIrRel.Aliquota," + Chr(13)
    SQL = SQL + " ContIrRel.Imposto," + Chr(13)
    SQL = SQL + " ContIrRel.Adcional," + Chr(13)
    SQL = SQL + " ContIrRel.Diferenca," + Chr(13)
    SQL = SQL + " ContIrRel.deDucoes," + Chr(13)
    SQL = SQL + " ContIrRel.Pagar," + Chr(13)
    SQL = SQL + " ContIrDeducaoRel.Sequencia," + Chr(13)
    SQL = SQL + " ContIrDeducaoRel.Valor," + Chr(13)
    SQL = SQL + " ContIrcsll.Registro," + Chr(13)
    SQL = SQL + " ContIrcsll.Empresa," + Chr(13)
    SQL = SQL + " ContIrcsll.Data," + Chr(13)
    SQL = SQL + " ContIrcsll.TipoMta," + Chr(13)
    SQL = SQL + " CadEmpresa.Nome," + Chr(13)
    SQL = SQL + " ContPlano.Classificacao," + Chr(13)
    SQL = SQL + " ContPlano.Descricao" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContIrRel ContIrRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContIrDeducaoRel ContIrDeducaoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContIrcsll ContIrcsll," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContPlano ContPlano" + Chr(13)
    SQL = SQL + " WHERE ContIrRel.Registro = ContIrDeducaoRel.Registro" + Chr(13)
    SQL = SQL + " AND   ContIrRel.Registro = ContIrcsll.Registro" + Chr(13)
    SQL = SQL + " AND   ContIrcsll.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContIrDeducaoRel.Redutor = ContPlano.Redutor" + Chr(13)
    SQL = SQL + " AND   ContIrDeducaoRel.Empresa = ContPlano.Empresa" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContIrDeducaoRel.Sequencia ASC" + Chr(13)
End Sub
Private Sub SQL_ContCsll()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     ContCsllRel.BaseCalculo," + Chr(13)
    SQL = SQL + "     ContCsllRel.Aliquota," + Chr(13)
    SQL = SQL + "     ContCsllRel.Imposto," + Chr(13)
    SQL = SQL + "     ContCsllRel.Adicao," + Chr(13)
    SQL = SQL + "     ContCsllRel.Total," + Chr(13)
    SQL = SQL + "     ContCsllRel.deDucoes," + Chr(13)
    SQL = SQL + "     ContCsllRel.Pagar," + Chr(13)
    SQL = SQL + "     ContCsllDeducaoRel.Sequencia," + Chr(13)
    SQL = SQL + "     ContCsllDeducaoRel.Valor," + Chr(13)
    SQL = SQL + "     ContIrcsll.Registro," + Chr(13)
    SQL = SQL + "     ContIrcsll.Empresa," + Chr(13)
    SQL = SQL + "     ContIrcsll.Data," + Chr(13)
    SQL = SQL + "     ContIrcsll.TipoMta," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     ContPlano.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlano.Descricao" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContCsllRel ContCsllRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContCsllDeducaoRel ContCsllDeducaoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContIrcsll ContIrcsll," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContPlano ContPlano" + Chr(13)
    SQL = SQL + " WHERE ContCsllRel.Registro = ContCsllDeducaoRel.Registro" + Chr(13)
    SQL = SQL + " AND   ContCsllRel.Registro = ContIrcsll.Registro" + Chr(13)
    SQL = SQL + " AND   ContIrcsll.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContCsllDeducaoRel.Redutor = ContPlano.Redutor" + Chr(13)
    SQL = SQL + " AND   ContCsllDeducaoRel.Empresa = ContPlano.Empresa" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContCsllDeducaoRel.Sequencia ASC" + Chr(13)
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub Form_Unload(Cancel As Integer)
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
End Sub
