VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmCombCombustivel 
   Caption         =   "Cadastro de Combustíveis "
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
   Icon            =   "FrmCombCombustivel.frx":0000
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
      Top             =   400
      Width           =   11355
      Begin VB.Frame FraImportarGeral 
         Height          =   5950
         Left            =   11130
         TabIndex        =   78
         Top             =   5490
         Width           =   11400
         Begin VBUProgressBarControl.VBUProgress Termometro2 
            Height          =   255
            Left            =   270
            Top             =   4470
            Visible         =   0   'False
            Width           =   10875
            _ExtentX        =   19182
            _ExtentY        =   450
            BackColor       =   12632256
            ForeColor       =   16777215
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            FillColor       =   255
            Picture         =   "FrmCombCombustivel.frx":08CA
            FillStyle       =   1
            Value           =   50
            FillAppearance  =   1
            CaptionStyle    =   1
         End
         Begin Threed.SSFrame FraDataGeral 
            Height          =   540
            Left            =   2880
            TabIndex        =   80
            Top             =   4950
            Width           =   5200
            _Version        =   65536
            _ExtentX        =   9172
            _ExtentY        =   952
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
            Begin VB.TextBox TxtDatGeralMin 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1200
               MaxLength       =   10
               TabIndex        =   82
               Top             =   200
               Width           =   1400
            End
            Begin VB.TextBox TxtDatGeralMax 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   2900
               MaxLength       =   10
               TabIndex        =   84
               Top             =   200
               Width           =   1400
            End
            Begin VB.CommandButton CmdImpGeral 
               Height          =   320
               Index           =   1
               Left            =   4725
               Picture         =   "FrmCombCombustivel.frx":08E6
               Style           =   1  'Graphical
               TabIndex        =   86
               ToolTipText     =   "Cancelar"
               Top             =   150
               Width           =   320
            End
            Begin VB.CommandButton CmdImpGeral 
               Height          =   320
               Index           =   0
               Left            =   4410
               Picture         =   "FrmCombCombustivel.frx":11B0
               Style           =   1  'Graphical
               TabIndex        =   85
               ToolTipText     =   "Importar"
               Top             =   150
               Width           =   320
            End
            Begin VB.Label LblPeriodoGeral 
               AutoSize        =   -1  'True
               Caption         =   "Período  :"
               Height          =   210
               Left            =   240
               TabIndex        =   81
               Top             =   210
               Width           =   675
            End
            Begin VB.Label LblPeriodoAGeral 
               AutoSize        =   -1  'True
               Caption         =   "A"
               Height          =   210
               Left            =   2700
               TabIndex        =   83
               Top             =   195
               Width           =   120
            End
         End
         Begin VB.Label LblImportacaoGeral 
            AutoSize        =   -1  'True
            Caption         =   "IMPORTAÇÃO GERAL"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   48
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00008000&
            Height          =   1110
            Left            =   480
            TabIndex        =   79
            Top             =   180
            Width           =   10185
         End
         Begin VB.Image Image2 
            BorderStyle     =   1  'Fixed Single
            Height          =   2505
            Left            =   4440
            Picture         =   "FrmCombCombustivel.frx":1A7A
            Stretch         =   -1  'True
            Top             =   1530
            Width           =   2505
         End
      End
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4515
         Left            =   90
         TabIndex        =   1
         Top             =   195
         Width           =   11265
         _ExtentX        =   19870
         _ExtentY        =   7964
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         TabCaption(0)   =   "Cadastro"
         TabPicture(0)   =   "FrmCombCombustivel.frx":2EB4
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "FraPrincipalCadastro"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Movimentação"
         TabPicture(1)   =   "FrmCombCombustivel.frx":2ED0
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FraPrincipalMovimentacao"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).ControlCount=   1
         Begin VB.Frame FraPrincipalMovimentacao 
            Height          =   4000
            Left            =   -74880
            TabIndex        =   29
            Top             =   350
            Width           =   11000
            Begin VB.Frame FraMovPrincipal 
               Caption         =   "FraMovPrincipal"
               Height          =   3105
               Left            =   250
               TabIndex        =   30
               Top             =   450
               Width           =   10500
               Begin VB.Frame FraMov 
                  Caption         =   "FraMov"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   31
                  Top             =   150
                  Width           =   10300
                  Begin VB.HScrollBar ScrollMov 
                     Height          =   255
                     LargeChange     =   1100
                     Left            =   2700
                     Max             =   6010
                     SmallChange     =   600
                     TabIndex        =   35
                     Top             =   2340
                     Width           =   7400
                  End
                  Begin VB.Frame FraMovBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   32
                     Top             =   2300
                     Width           =   1300
                     Begin Threed.SSCommand CmdMov 
                        Height          =   300
                        Index           =   0
                        Left            =   0
                        TabIndex        =   33
                        ToolTipText     =   "Incluir/Alterar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmCombCombustivel.frx":2EEC
                     End
                     Begin Threed.SSCommand CmdMov 
                        Height          =   300
                        Index           =   1
                        Left            =   300
                        TabIndex        =   34
                        ToolTipText     =   "Excluir"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmCombCombustivel.frx":3206
                     End
                  End
                  Begin VB.Frame FraMovBase 
                     Caption         =   "FraMovBase"
                     Height          =   2100
                     Left            =   680
                     TabIndex        =   36
                     Top             =   120
                     Width           =   9500
                     Begin VB.Frame FraMovNavega 
                        Caption         =   "FraMovNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   37
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridMov 
                           Bindings        =   "FrmCombCombustivel.frx":3360
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   38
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
                           ColumnCount     =   10
                           BeginProperty Column00 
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
                           BeginProperty Column01 
                              DataField       =   "Inicial"
                              Caption         =   "Inicial"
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
                           BeginProperty Column02 
                              DataField       =   "Diferenca"
                              Caption         =   "Diferença"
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
                              DataField       =   "Entradas"
                              Caption         =   "Entradas"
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
                              DataField       =   "Disponivel"
                              Caption         =   "Disponivel"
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
                              DataField       =   "Saidas"
                              Caption         =   "Saidas"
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
                              DataField       =   "Escritural"
                              Caption         =   "Escritural"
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
                              DataField       =   "Perda"
                              Caption         =   "Perda"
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
                              DataField       =   "Ganho"
                              Caption         =   "Ganho"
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
                              DataField       =   "Final"
                              Caption         =   "Final"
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
                                 ColumnWidth     =   1005,165
                              EndProperty
                              BeginProperty Column01 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1005,165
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
                           EndProperty
                        End
                     End
                     Begin VB.Frame FraMovDados 
                        Caption         =   "                                                                                           FraMovDados"
                        Height          =   500
                        Left            =   150
                        TabIndex        =   39
                        Top             =   1410
                        Width           =   13300
                        Begin VB.TextBox TxtGridMov 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   2
                           Left            =   900
                           TabIndex        =   42
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridMov 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   9
                           Left            =   2940
                           Locked          =   -1  'True
                           TabIndex        =   49
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridMov 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   8
                           Left            =   2625
                           TabIndex        =   48
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridMov 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   7
                           Left            =   2340
                           TabIndex        =   47
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridMov 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   6
                           Left            =   2055
                           Locked          =   -1  'True
                           TabIndex        =   46
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridMov 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   5
                           Left            =   1770
                           TabIndex        =   45
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridMov 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   4
                           Left            =   1485
                           Locked          =   -1  'True
                           TabIndex        =   44
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridMov 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   3
                           Left            =   1200
                           TabIndex        =   43
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridMov 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           Locked          =   -1  'True
                           TabIndex        =   41
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridMov 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   360
                           TabIndex        =   40
                           Top             =   0
                           Width           =   280
                        End
                     End
                  End
                  Begin VB.CommandButton CmdMovFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCombCombustivel.frx":3378
                     Style           =   1  'Graphical
                     TabIndex        =   50
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdMovPrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCombCombustivel.frx":3C42
                     Style           =   1  'Graphical
                     TabIndex        =   51
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdMovNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCombCombustivel.frx":450C
                     Style           =   1  'Graphical
                     TabIndex        =   52
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdMovLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCombCombustivel.frx":4DD6
                     Style           =   1  'Graphical
                     TabIndex        =   53
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin MSComctlLib.Slider CmdMovScroll 
                     Height          =   1335
                     Left            =   450
                     TabIndex        =   54
                     Top             =   420
                     Width           =   285
                     _ExtentX        =   503
                     _ExtentY        =   2355
                     _Version        =   393216
                     OLEDropMode     =   1
                     Orientation     =   1
                     TickStyle       =   3
                  End
                  Begin Threed.SSCommand CmdBuscar 
                     Height          =   570
                     Left            =   60
                     TabIndex        =   70
                     ToolTipText     =   "Buscar Movimentos do Período"
                     Top             =   2130
                     Visible         =   0   'False
                     Width           =   540
                     _Version        =   65536
                     _ExtentX        =   952
                     _ExtentY        =   1005
                     _StockProps     =   78
                     BevelWidth      =   1
                     AutoSize        =   1
                     Picture         =   "FrmCombCombustivel.frx":56A0
                  End
               End
            End
            Begin VBUProgressBarControl.VBUProgress Termometro 
               Height          =   255
               Left            =   5520
               Top             =   3630
               Visible         =   0   'False
               Width           =   5235
               _ExtentX        =   9234
               _ExtentY        =   450
               BackColor       =   12632256
               ForeColor       =   16777215
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               FillColor       =   255
               Picture         =   "FrmCombCombustivel.frx":5F7A
               FillStyle       =   1
               Value           =   50
               FillAppearance  =   1
               CaptionStyle    =   1
            End
            Begin Threed.SSFrame FraData 
               Height          =   540
               Left            =   255
               TabIndex        =   71
               Top             =   3450
               Visible         =   0   'False
               Width           =   5160
               _Version        =   65536
               _ExtentX        =   9102
               _ExtentY        =   952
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
               Begin VB.CommandButton CmdImp 
                  Height          =   320
                  Index           =   0
                  Left            =   4410
                  Picture         =   "FrmCombCombustivel.frx":5F96
                  Style           =   1  'Graphical
                  TabIndex        =   76
                  ToolTipText     =   "Importar"
                  Top             =   150
                  Width           =   320
               End
               Begin VB.CommandButton CmdImp 
                  Height          =   320
                  Index           =   1
                  Left            =   4725
                  Picture         =   "FrmCombCombustivel.frx":6860
                  Style           =   1  'Graphical
                  TabIndex        =   77
                  ToolTipText     =   "Cancelar"
                  Top             =   150
                  Width           =   320
               End
               Begin VB.TextBox TxtDatMax 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   2900
                  MaxLength       =   10
                  TabIndex        =   75
                  Top             =   200
                  Width           =   1400
               End
               Begin VB.TextBox TxtDatMin 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   1200
                  MaxLength       =   10
                  TabIndex        =   73
                  Top             =   200
                  Width           =   1400
               End
               Begin VB.Label Label6 
                  AutoSize        =   -1  'True
                  Caption         =   "A"
                  Height          =   210
                  Left            =   2700
                  TabIndex        =   74
                  Top             =   195
                  Width           =   120
               End
               Begin VB.Label LblPeriodo 
                  AutoSize        =   -1  'True
                  Caption         =   "Período  :"
                  Height          =   210
                  Left            =   240
                  TabIndex        =   72
                  Top             =   210
                  Width           =   675
               End
            End
         End
         Begin VB.Frame FraPrincipalCadastro 
            Height          =   4000
            Left            =   120
            TabIndex        =   2
            Top             =   350
            Width           =   11000
            Begin VB.TextBox TxtProduto 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1170
               MaxLength       =   7
               TabIndex        =   25
               Top             =   3525
               Width           =   840
            End
            Begin VB.TextBox TxtNome 
               Height          =   315
               Left            =   1575
               MaxLength       =   30
               TabIndex        =   6
               Top             =   585
               Width           =   3600
            End
            Begin VB.TextBox TxtEmpresa 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2985
               Locked          =   -1  'True
               MaxLength       =   2
               TabIndex        =   68
               Top             =   225
               Width           =   420
            End
            Begin VB.TextBox TxtCodigo 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1575
               MaxLength       =   2
               TabIndex        =   4
               Top             =   225
               Width           =   420
            End
            Begin VB.TextBox TxtAnp 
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
               Left            =   9225
               MaxLength       =   9
               TabIndex        =   28
               ToolTipText     =   "Código da Agência Nacional de Petróleo para Combustíveis"
               Top             =   3525
               Width           =   1080
            End
            Begin Threed.SSFrame SSFrame2 
               Height          =   1125
               Left            =   390
               TabIndex        =   7
               Top             =   930
               Width           =   7500
               _Version        =   65536
               _ExtentX        =   13229
               _ExtentY        =   1984
               _StockProps     =   14
               Caption         =   "Preço Praticado"
               ForeColor       =   192
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               Alignment       =   2
               Begin VB.TextBox TxtVendaVista 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   250
                  MaxLength       =   16
                  TabIndex        =   9
                  Top             =   650
                  Width           =   1920
               End
               Begin VB.TextBox TxtVendaPrazo 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   2800
                  MaxLength       =   16
                  TabIndex        =   11
                  Top             =   650
                  Width           =   1920
               End
               Begin VB.TextBox TxtVendaConvenio 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   5300
                  MaxLength       =   16
                  TabIndex        =   13
                  Top             =   650
                  Width           =   1920
               End
               Begin VB.Label LblVendaVista 
                  AutoSize        =   -1  'True
                  Caption         =   "&Vista :"
                  Height          =   210
                  Left            =   250
                  TabIndex        =   8
                  Top             =   400
                  Width           =   465
               End
               Begin VB.Label LblVendaPrazo 
                  AutoSize        =   -1  'True
                  Caption         =   "&Prazo :"
                  Height          =   210
                  Left            =   2800
                  TabIndex        =   10
                  Top             =   400
                  Width           =   510
               End
               Begin VB.Label LblVendaConvenio 
                  AutoSize        =   -1  'True
                  Caption         =   "&Convênio :"
                  Height          =   210
                  Left            =   5300
                  TabIndex        =   12
                  Top             =   400
                  Width           =   765
               End
            End
            Begin Threed.SSFrame SSFrame1 
               Height          =   1275
               Left            =   400
               TabIndex        =   14
               Top             =   2100
               Width           =   7500
               _Version        =   65536
               _ExtentX        =   13229
               _ExtentY        =   2249
               _StockProps     =   14
               Caption         =   "Última Entrada"
               ForeColor       =   192
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               Alignment       =   2
               Enabled         =   0   'False
               Begin VB.TextBox TxtUltForn 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   1200
                  MaxLength       =   7
                  TabIndex        =   16
                  Top             =   400
                  Width           =   840
               End
               Begin VB.TextBox TxtUltQtd 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   3150
                  MaxLength       =   13
                  TabIndex        =   21
                  Top             =   800
                  Width           =   1560
               End
               Begin VB.TextBox TxtUltData 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   1170
                  MaxLength       =   10
                  TabIndex        =   19
                  Top             =   800
                  Width           =   1200
               End
               Begin VB.TextBox TxtUltCusto 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   5460
                  MaxLength       =   16
                  TabIndex        =   23
                  Top             =   800
                  Width           =   1920
               End
               Begin VB.Label LblUltForn 
                  AutoSize        =   -1  'True
                  Caption         =   "&Fornecedor :"
                  Height          =   210
                  Left            =   250
                  TabIndex        =   15
                  Top             =   400
                  Width           =   930
               End
               Begin VB.Label LblUltFornDescricao 
                  BackColor       =   &H80000005&
                  BorderStyle     =   1  'Fixed Single
                  Height          =   315
                  Left            =   2100
                  TabIndex        =   17
                  Top             =   400
                  Width           =   5265
               End
               Begin VB.Label LblUltQtd 
                  AutoSize        =   -1  'True
                  Caption         =   "&Quant :"
                  Height          =   210
                  Left            =   2580
                  TabIndex        =   20
                  Top             =   800
                  Width           =   525
               End
               Begin VB.Label LblUltData 
                  AutoSize        =   -1  'True
                  Caption         =   "&Data :"
                  Height          =   210
                  Left            =   250
                  TabIndex        =   18
                  Top             =   800
                  Width           =   420
               End
               Begin VB.Label LblUltCusto 
                  AutoSize        =   -1  'True
                  Caption         =   "&Custo :"
                  Height          =   210
                  Left            =   4890
                  TabIndex        =   22
                  Top             =   800
                  Width           =   510
               End
            End
            Begin VB.Image Image1 
               BorderStyle     =   1  'Fixed Single
               Height          =   1575
               Left            =   9000
               Picture         =   "FrmCombCombustivel.frx":712A
               Stretch         =   -1  'True
               Top             =   300
               Width           =   1635
            End
            Begin VB.Label LblProdutoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2050
               TabIndex        =   26
               Top             =   3525
               Width           =   5800
            End
            Begin VB.Label LblProduto 
               AutoSize        =   -1  'True
               Caption         =   "&Produto :"
               Height          =   210
               Index           =   0
               Left            =   400
               TabIndex        =   24
               Top             =   3525
               Width           =   645
            End
            Begin VB.Label LblNome 
               AutoSize        =   -1  'True
               Caption         =   "&Nome :"
               Height          =   210
               Left            =   400
               TabIndex        =   5
               Top             =   585
               Width           =   495
            End
            Begin VB.Label LblEmpresaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   3480
               TabIndex        =   69
               Top             =   225
               Width           =   4455
            End
            Begin VB.Label LblEmpresa 
               AutoSize        =   -1  'True
               Caption         =   "&Empresa :"
               Height          =   210
               Left            =   2175
               TabIndex        =   67
               Top             =   225
               Width           =   720
            End
            Begin VB.Label LblCodigo 
               AutoSize        =   -1  'True
               Caption         =   "&Código :"
               Height          =   210
               Left            =   400
               TabIndex        =   3
               Top             =   225
               Width           =   585
            End
            Begin VB.Label LblProduto 
               AutoSize        =   -1  'True
               Caption         =   "&ANP : "
               Height          =   210
               Index           =   73
               Left            =   8715
               TabIndex        =   27
               Top             =   3525
               Width           =   450
            End
         End
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   56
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
         TabIndex        =   57
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCombCombustivel.frx":18093
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   58
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCombCombustivel.frx":187E5
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   59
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
         TabIndex        =   60
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCombCombustivel.frx":18F37
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   61
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCombCombustivel.frx":19689
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   62
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCombCombustivel.frx":19DDB
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   315
         Left            =   5535
         TabIndex        =   63
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   7360
         TabIndex        =   64
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10950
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
         Left            =   -90
         Top             =   5400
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
               Picture         =   "FrmCombCombustivel.frx":1A375
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombCombustivel.frx":1A691
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombCombustivel.frx":1A9AD
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombCombustivel.frx":1ACC9
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombCombustivel.frx":1B5A5
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombCombustivel.frx":1B8C1
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombCombustivel.frx":1BD15
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombCombustivel.frx":1C169
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombCombustivel.frx":1C485
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombCombustivel.frx":1C79F
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10740
         TabIndex        =   55
         ToolTipText     =   "Efetivar"
         Top             =   5070
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmCombCombustivel.frx":1D079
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
         TabIndex        =   66
         Top             =   4770
         Width           =   11265
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   65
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
            Key             =   "CmdImportar"
            Object.ToolTipText     =   "Importar Todos os Combustiveis"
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
Attribute VB_Name = "FrmCombCombustivel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblCombCombustivel As Recordset
Dim TblCombCombustivelAux As Recordset
Dim Codigo As String
Dim TabelaCriada As String
'********************************************************************************************************************************
'************************************************* MOV **************************************************************************
'********************************************************************************************************************************
Dim ColunaMovSel As String
Dim WithEvents TblGridCombCombustivelMov As Recordset
Attribute TblGridCombCombustivelMov.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    '********************************************* MOV **************************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "CombCombustivelMovTmp"
    IndiceTmp = "Codigo, Data"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* MOV **************************************************************************
    '****************************************************************************************************************************
    Set TblGridCombCombustivelMov = New Recordset
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    FraImportarGeral.Left = 0
    FraImportarGeral.Top = 0
    FraImportarGeral.Visible = False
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
    TlbOpcoes.Buttons(11).Enabled = False
    Ativa_Campos
    Limpa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtCodigo.Enabled = True
    TxtEmpresa.Enabled = True
    TxtNome.Enabled = True
    TxtUltForn.Enabled = True
    TxtUltData.Enabled = True
    TxtUltQtd.Enabled = True
    TxtUltCusto.Enabled = True
    TxtVendaVista.Enabled = True
    TxtVendaPrazo.Enabled = True
    TxtVendaConvenio.Enabled = True
    TxtProduto.Enabled = True
    TxtAnp.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtEmpresa.Enabled = False
    TxtNome.Enabled = False
    TxtUltForn.Enabled = False
    TxtUltData.Enabled = False
    TxtUltQtd.Enabled = False
    TxtUltCusto.Enabled = False
    TxtVendaVista.Enabled = False
    TxtVendaPrazo.Enabled = False
    TxtVendaConvenio.Enabled = False
    TxtProduto.Enabled = False
    TxtAnp.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblCombCombustivel.EOF Or TblCombCombustivel.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM CombCombustivel WHERE Codigo = " + MSqlStr(TblCombCombustivel("Codigo"))
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCombCombustivelAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCombCombustivelAux("Codigo"))) Then TxtCodigo = Trim(TblCombCombustivelAux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblCombCombustivelAux("Empresa"))) Then TxtEmpresa = Trim(TblCombCombustivelAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblCombCombustivelAux("Nome"))) Then TxtNome = Trim(TblCombCombustivelAux("Nome")) Else TxtNome = ""
    If Not (IsNull(TblCombCombustivelAux("UltForn"))) Then TxtUltForn = Trim(TblCombCombustivelAux("UltForn")) Else TxtUltForn = ""
    If Not (IsNull(TblCombCombustivelAux("UltData"))) Then TxtUltData = Trim(TblCombCombustivelAux("UltData")) Else TxtUltData = ""
    If Not (IsNull(TblCombCombustivelAux("UltQtd"))) Then TxtUltQtd = MFormat(TblCombCombustivelAux("UltQtd"), "99999999#,###")
    If Not (IsNull(TblCombCombustivelAux("UltCusto"))) Then TxtUltCusto = MFormat(TblCombCombustivelAux("UltCusto"), "99999999999#,###")
    If Not (IsNull(TblCombCombustivelAux("VendaVista"))) Then TxtVendaVista = MFormat(TblCombCombustivelAux("VendaVista"), "99999999999#,###")
    If Not (IsNull(TblCombCombustivelAux("VendaPrazo"))) Then TxtVendaPrazo = MFormat(TblCombCombustivelAux("VendaPrazo"), "99999999999#,###")
    If Not (IsNull(TblCombCombustivelAux("VendaConvenio"))) Then TxtVendaConvenio = MFormat(TblCombCombustivelAux("VendaConvenio"), "99999999999#,###")
    If Not (IsNull(TblCombCombustivelAux("Produto"))) Then TxtProduto = Trim(TblCombCombustivelAux("Produto")) Else TxtProduto = ""
    DescricaoEmpresa
    DescricaoUltForn
    DescricaoProduto
    Codigo = TxtCodigo
    DispLblNavegacao
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DisplayMov
End Sub
Private Sub DispLblNavegacao()
    If TxtCodigo <> "" Then
        LblNavegacao = TxtCodigo + " " + TxtNome
        LblNavegacao.Visible = True
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtCodigo = "" Then Exit Sub
    For A = 0 To 9
        TxtGridMov(A) = ""
    Next A
    Botao_Gravar
End Sub
Private Sub Gravar_Tabela()
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        '****************************************************************************************************************************
        '************************* ATUALIZA CADPRODUTOCUSTO *************************************************************************
        '****************************************************************************************************************************
        SQL = "SELECT * FROM CadProdutoCusto" + Chr(13)
        SQL = SQL + " WHERE (Codigo,Empresa,Data) IN (" + Chr(13)
        SQL = SQL + "                                 SELECT Codigo,Empresa,MAX(Data)" + Chr(13)
        SQL = SQL + "                                 FROM CadProdutoCusto" + Chr(13)
        SQL = SQL + "                                 WHERE Codigo  = " + MSqlStr(TxtProduto) + Chr(13)
        SQL = SQL + "                                 AND   Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
        SQL = SQL + "                                 GROUP BY Codigo,Empresa" + Chr(13)
        SQL = SQL + "                                )" + Chr(13)
        Set TblConsProd = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsProd.EOF) Then
            If MVal(TxtVendaVista) <> TblConsProd("Praticado") Then
                If CDate(TblConsProd("Data")) <> CDate(Date) Then
                    SQL = "INSERT INTO CadProdutoCusto (" + Chr(13)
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
                    SQL = SQL + MSqlStr(TxtProduto) + ", " + Chr(13)
                    SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
                    SQL = SQL + MSqlDat(Date) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(TblConsProd("ReposicaoCx")) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(TblConsProd("ReposicaoUn")) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(TblConsProd("ReducaoCustoBase")) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(TblConsProd("FreteTipo")) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(TblConsProd("Frete")) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(TblConsProd("FreteValor")) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(TblConsProd("Ipi")) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(TblConsProd("IpiValor")) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(TblConsProd("Icms")) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(TblConsProd("IcmsValor")) + ", " + Chr(13)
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
                    SQL = SQL + MSqlNum(TblConsProd("Margem")) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(TblConsProd("Venda")) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(TxtVendaVista) + ", " + Chr(13)
                    SQL = SQL + MSqlStr(UsuarioOracle) + ", " + Chr(13)
                    SQL = SQL + AspTip + "AJUSTADO PELO SISTEMA POSTO" + AspTip + ", " + Chr(13)
                    SQL = SQL + MSqlNum(TblConsProd("Operacional")) + " ) " + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                 Else
                    SQL = " UPDATE CadProdutoCusto SET " + Chr(13)
                    SQL = SQL + " Praticado = " + MSqlNum(TxtVendaVista) + Chr(13)
                    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtProduto) + Chr(13)
                    SQL = SQL + " AND   Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
                    SQL = SQL + " AND   Data = " + MSqlDat(Date)
                    AbreTabela.SqlSELECT (SQL)
                 End If
            End If
        Else
            SQL = "SELECT * FROM CadProdutoCOperacional WHERE Empresa = " + MSqlStr(TxtEmpresa)
            Set TblConsCalcCus = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsCalcCus.EOF) Then
               CustoOperacional = TblConsCalcCus("Percentual")
            Else
               CustoOperacional = 0
            End If
            Set TblConsCalcCus = Nothing
            '****************************************************************************************************************************
            SQL = "SELECT * FROM CadProduto" + Chr(13)
            SQL = SQL + " WHERE Codigo  = " + MSqlStr(TxtProduto)
            Set TblConsProd = AbreTabela.SqlSELECT(SQL)
            '****************************************************************************************************************************
            SQL = "INSERT INTO CadProdutoCusto (" + Chr(13)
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
            SQL = SQL + MSqlStr(TxtProduto) + ", " + Chr(13)
            SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
            SQL = SQL + MSqlDat(Date) + ", " + Chr(13)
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
            SQL = SQL + MSqlNum(TblConsProd("Margem")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TblConsProd("Venda")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtVendaVista) + ", " + Chr(13)
            SQL = SQL + MSqlStr(UsuarioOracle) + ", " + Chr(13)
            SQL = SQL + AspTip + "INCLUIDO PELO SISTEMA POSTO" + AspTip + ", " + Chr(13)
            SQL = SQL + MSqlNum(CustoOperacional) + " ) " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
        '****************************************************************************************************************************
        '************************* ATUALIZA CADPRODUTO-ANP***************************************************************************
        '****************************************************************************************************************************
        SQL = " UPDATE CadProduto SET " + Chr(13)
        SQL = SQL + " Anp = " + MSqlStr(TxtAnp) + Chr(13)
        SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtProduto) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Nome": CpoTxt(NCpo) = TxtNome: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "UltForn": CpoTxt(NCpo) = TxtUltForn: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "UltData": CpoTxt(NCpo) = TxtUltData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "UltQtd": CpoTxt(NCpo) = TxtUltQtd: CpoMas(NCpo) = "99999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "UltCusto": CpoTxt(NCpo) = TxtUltCusto: CpoMas(NCpo) = "9999999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "VendaVista": CpoTxt(NCpo) = TxtVendaVista: CpoMas(NCpo) = "9999999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "VendaPrazo": CpoTxt(NCpo) = TxtVendaPrazo: CpoMas(NCpo) = "9999999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "VendaConvenio": CpoTxt(NCpo) = TxtVendaConvenio: CpoMas(NCpo) = "9999999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Produto": CpoTxt(NCpo) = TxtProduto: CpoMas(NCpo) = "#####-#"
    '****************************************************************************************************************************
    '********************************************* MOV **************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE CombCombustivelMov WHERE Codigo = " + MSqlStr(TxtCodigo) + " AND Empresa = " + MSqlStr(TxtEmpresa)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE CombCombustivel WHERE Codigo = " + MSqlStr(TxtCodigo)
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO CombCombustivel(" + Chr(13)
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
        '********************************************* MOV **************************************************************************
        '****************************************************************************************************************************
        SQL = "INSERT INTO CombCombustivelMov "
        SQL = SQL + " SELECT * FROM CombCombustivelMovTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CombCombustivel SET " + Chr(13)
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
        '********************************************* MOV **************************************************************************
        '****************************************************************************************************************************
        SQL = "INSERT INTO CombCombustivelMov "
        SQL = SQL + " SELECT * FROM CombCombustivelMovTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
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
    If TxtCodigo = "" Then Exit Sub
    '****************************************************************************************************************************
    If Opcao <> "C" Then TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    FocoPoint = False
    TxtCodigo = ""
    TxtEmpresa = ""
    TxtNome = ""
    TxtUltForn = ""
    TxtUltData = ""
    TxtUltQtd = ""
    TxtUltCusto = ""
    TxtVendaVista = ""
    TxtVendaPrazo = ""
    TxtVendaConvenio = ""
    TxtProduto = ""
    LblEmpresaDescricao.Caption = ""
    LblUltFornDescricao.Caption = ""
    LblProdutoDescricao.Caption = ""
    TxtAnp = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DisplayMov
    '****************************************************************************************************************************
    '********************************************* MOV **************************************************************************
    '****************************************************************************************************************************
    ScrollMov = 0
    For A = 0 To 9
        TxtGridMov(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE CombCombustivelMovTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCombCombustivelMov.Close
    On Error GoTo 0
    SQL = "SELECT 1 FROM DUAL"
    TblGridCombCombustivelMov.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridMov.DataSource = TblGridCombCombustivelMov
    '****************************************************************************************************************************
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtCodigo Then Exit Sub
    TabelaCriada = TxtCodigo
    '****************************************************************************************************************************
    '********************************************* MOV **************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE CombCombustivelMovTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO CombCombustivelMovTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CombCombustivelMov " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + " AND   Empresa= " + MSqlStr(TxtEmpresa)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraMovDados.Enabled = True
    Else
        FraMovDados.Enabled = False
    End If
End Sub
Private Sub PosicionarGrid()
    '****************************************************************************************************************************
    '********************************************* MOV **************************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollMov.Min = 0
    ScrollMov.Value = 0
    ScrollMov.Max = 0
    For A = 0 To 9
        TxtGridMov(A).Alignment = DBGridMov.Columns(A).Alignment
        TxtGridMov(A).Top = 0
        TxtGridMov(A).Left = PosL
        TxtGridMov(A).Width = DBGridMov.Columns(A).Width
        ScrollMov.Max = ScrollMov.Max + DBGridMov.Columns(A).Width
        PosL = PosL + DBGridMov.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraMovPrincipal.Caption = ""
    FraMov.Caption = ""
    FraMovBase.Caption = ""
    FraMovNavega.Caption = ""
    FraMovDados.Caption = ""
    FraMovBase.BorderStyle = 0
    FraMovNavega.BorderStyle = 0
    FraMovDados.BorderStyle = 0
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
    FraMovDados.Left = 0
    FraMovDados.Top = 1600
    FraMovDados.Height = 500
    FraMovDados.Width = PosL + 200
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
Private Sub ScrollMov_Change()
    '****************************************************************************************************************************
    '********************************************* MOV **************************************************************************
    '****************************************************************************************************************************
    FraMovNavega.Left = -ScrollMov.Value
    FraMovDados.Left = -ScrollMov.Value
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
        FraMovDados.Enabled = True
    Else
        FraMovDados.Enabled = False
    End If
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 1 Then
        If Opcao = "I" Or Opcao = "A" Then
            CmdMov_Click (0)
        Else
            CmdMov(0).SetFocus
        End If
    End If
End Sub
Private Sub Botao_Gravar()
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************

        '************************************************************************************************************************
        'If TxtCodigo  = "" Then TxtCodigo.SetFocus : Exit Sub
        'If TxtEmpresa  = "" Then TxtEmpresa.SetFocus : Exit Sub
        'If TxtNome  = "" Then TxtNome.SetFocus : Exit Sub
        'If TxtUltForn  = "" Then TxtUltForn.SetFocus : Exit Sub
        'If TxtUltData  = "" Then TxtUltData.SetFocus : Exit Sub
        'If TxtUltQtd  = "" Then TxtUltQtd.SetFocus : Exit Sub
        'If TxtUltCusto  = "" Then TxtUltCusto.SetFocus : Exit Sub
        'If TxtVendaVista  = "" Then TxtVendaVista.SetFocus : Exit Sub
        'If TxtVendaPrazo  = "" Then TxtVendaPrazo.SetFocus : Exit Sub
        'If TxtVendaConvenio  = "" Then TxtVendaConvenio.SetFocus : Exit Sub
        'If TxtProduto  = "" Then TxtProduto.SetFocus : Exit Sub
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
    CmdBuscar.Visible = False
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
        CmdBuscar.Visible = True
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
        FrmGridCombCombustivel.Show
    End If
    If Button.Key = "CmdImportar" Then
        Desativa_Botao
        ImportarGeral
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
    Rpt = "CombCombustivel.Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("CombCombustivel.rpt") Then Sql_CombCombustivel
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
Private Sub Sql_CombCombustivel()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     CombCombustivel.Codigo," + Chr(13)
    SQL = SQL + "     CombCombustivel.Empresa," + Chr(13)
    SQL = SQL + "     CombCombustivel.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".CombCombustivel CombCombustivel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel" + Chr(13)
    SQL = SQL + " WHERE CombCombustivel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CombCombustivel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CombCombustivel.Codigo ASC" + Chr(13)
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Codigo <> TxtCodigo Then
            SQL = "SELECT Codigo FROM CadCombCombustivel WHERE Codigo = " + MSqlStr(TxtCodigo)
            SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
            Set TblCombCombustivel = AbreTabela.SqlSELECT(SQL)
            If Not (TblCombCombustivel.EOF) Then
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
    TblCombCombustivel.MoveFirst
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
    If TblCombCombustivel.BOF Then Exit Sub
    TblCombCombustivel.MovePrevious
    If TblCombCombustivel.BOF Then Exit Sub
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
    If TblCombCombustivel.EOF Then Exit Sub
    TblCombCombustivel.MoveNext
    If TblCombCombustivel.EOF Then Exit Sub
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
    TblCombCombustivel.MoveLast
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
    Navega.SelStart = TblCombCombustivel.AbsolutePosition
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
    TblCombCombustivel.MoveFirst
    TblCombCombustivel.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM CombCombustivel"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM CombCombustivel"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Codigo"
    Set TblCombCombustivel = AbreTabela.SqlSELECT(SQL)
    TblCombCombustivel.MoveFirst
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
    SQL = "SELECT Count(*) FROM CombCombustivel"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM CombCombustivel"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblCombCombustivel = AbreTabela.SqlSELECT(SQL)
    TblCombCombustivel.MoveFirst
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
Private Sub TxtCodigo_GotFocus()
    If Opcao = "" Then Exit Sub
    If Opcao = "I" Then
        If TxtCodigo = "" Then
            TxtCodigo = MFormat(MVal(PSqlMaxReg("CombCombustivel", "Codigo")) + 1, "##")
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
        FrmGridCombCombustivel.Show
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
    SQL = "SELECT Codigo FROM CombCombustivel WHERE Codigo = " + MSqlStr(TxtCodigo)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCombCombustivel = AbreTabela.SqlSELECT(SQL)
    If Not (TblCombCombustivel.EOF) Then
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
Private Sub TxtUltForn_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtUltForn.SelStart = 0
    TxtUltForn.SelLength = Len(TxtUltForn)
    TxtUltForn.BackColor = &H80000016
End Sub
Private Sub TxtUltForn_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtUltForn = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtUltForn
        FrmGridUltForn.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtUltForn_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtUltForn_LostFocus()
    TxtUltForn.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtUltForn) <> 0 Then
        TxtUltForn = MFormat(TxtUltForn, "#####-#")
        DescricaoUltForn
    End If
End Sub
Private Sub DescricaoUltForn()
    If TxtUltForn = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadFornecedor WHERE Codigo = " + MSqlStr(TxtUltForn)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblUltFornDescricao.Caption = TblCons("Nome")
    Else
        LblUltFornDescricao.Caption = ""
        If TxtUltForn <> "" Then
            MsgBox "Ult.Fornecedor Não Cadastrado", vbExclamation, "Atenção"
            TxtUltForn = ""
            TxtUltForn.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtUltData_GotFocus()
    If TxtCodigo <> "" And (TxtUltData = "" Or Val(TxtUltData) = 0) Then
        TxtUltData = CStr(TblWorkEmp("Data"))
    End If
    TxtUltData.SelStart = 0
    TxtUltData.SelLength = Len(TxtUltData)
    TxtUltData.BackColor = &H80000016
End Sub
Private Sub TxtUltData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtUltData_KeyPress(KeyAscii As Integer)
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
Private Sub TxtUltData_LostFocus()
    TxtUltData.BackColor = &H80000005
    If Len(TxtUltData) <> 0 Then
        Set Foco = Me.TxtUltData
        TxtUltData = MFormat(TxtUltData, "##/##/####")
    End If
End Sub
Private Sub TxtUltQtd_GotFocus()
    TxtUltQtd.SelStart = 0
    TxtUltQtd.SelLength = Len(TxtUltQtd)
    TxtUltQtd.BackColor = &H80000016
End Sub
Private Sub TxtUltQtd_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtUltQtd_KeyPress(KeyAscii As Integer)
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
Private Sub TxtUltQtd_LostFocus()
    TxtUltQtd.BackColor = &H80000005
    If Len(TxtUltQtd) <> 0 Then
        TxtUltQtd = MFormat(TxtUltQtd, "99999999#,###")
    End If
End Sub
Private Sub TxtUltCusto_GotFocus()
    TxtUltCusto.SelStart = 0
    TxtUltCusto.SelLength = Len(TxtUltCusto)
    TxtUltCusto.BackColor = &H80000016
End Sub
Private Sub TxtUltCusto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtUltCusto_KeyPress(KeyAscii As Integer)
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
Private Sub TxtUltCusto_LostFocus()
    TxtUltCusto.BackColor = &H80000005
    If Len(TxtUltCusto) <> 0 Then
        TxtUltCusto = MFormat(TxtUltCusto, "99999999999#,###")
    End If
End Sub
Private Sub TxtVendaVista_GotFocus()
    TxtVendaVista.SelStart = 0
    TxtVendaVista.SelLength = Len(TxtVendaVista)
    TxtVendaVista.BackColor = &H80000016
End Sub
Private Sub TxtVendaVista_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVendaVista_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVendaVista_LostFocus()
    TxtVendaVista.BackColor = &H80000005
    If Len(TxtVendaVista) <> 0 Then
        TxtVendaVista = MFormat(TxtVendaVista, "99999999999#,###")
    End If
End Sub
Private Sub TxtVendaPrazo_GotFocus()
    TxtVendaPrazo.SelStart = 0
    TxtVendaPrazo.SelLength = Len(TxtVendaPrazo)
    TxtVendaPrazo.BackColor = &H80000016
End Sub
Private Sub TxtVendaPrazo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVendaPrazo_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVendaPrazo_LostFocus()
    TxtVendaPrazo.BackColor = &H80000005
    If Len(TxtVendaPrazo) <> 0 Then
        TxtVendaPrazo = MFormat(TxtVendaPrazo, "99999999999#,###")
    End If
End Sub
Private Sub TxtVendaConvenio_GotFocus()
    TxtVendaConvenio.SelStart = 0
    TxtVendaConvenio.SelLength = Len(TxtVendaConvenio)
    TxtVendaConvenio.BackColor = &H80000016
End Sub
Private Sub TxtVendaConvenio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVendaConvenio_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVendaConvenio_LostFocus()
    TxtVendaConvenio.BackColor = &H80000005
    If Len(TxtVendaConvenio) <> 0 Then
        TxtVendaConvenio = MFormat(TxtVendaConvenio, "99999999999#,###")
    End If
End Sub
Private Sub TxtProduto_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtProduto.SelStart = 0
    TxtProduto.SelLength = Len(TxtProduto)
    TxtProduto.BackColor = &H80000016
    If TxtProduto <> "" Then
        TxtProduto = MFormat(TxtProduto, "#####-#")
    End If
End Sub
Private Sub TxtProduto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProduto = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtProduto
        If IntegracaoTerceiros = False Then
            Transfer = "SETOR 90"
        End If
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtProduto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProduto_LostFocus()
    TxtProduto.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtProduto) <> 0 Then
        TxtProduto = MFormat(TxtProduto, "#####-#")
        DescricaoProduto
    End If
End Sub
Private Sub DescricaoProduto()
    If TxtProduto = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadProduto WHERE Codigo = " + MSqlStr(TxtProduto) + Chr(13)
    If IntegracaoTerceiros = False Then
       SQL = SQL + " AND Setor = '90'"
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblProdutoDescricao.Caption = TblCons("Nome")
        TxtAnp = TblCons("Anp")
    Else
        LblProdutoDescricao.Caption = ""
        TxtAnp = ""
        If TxtProduto <> "" Then
            MsgBox "Produto Não Cadastrado", vbExclamation, "Atenção"
            TxtProduto = ""
            TxtProduto.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtAnp_GotFocus()
    TxtAnp.SelStart = 0
    TxtAnp.SelLength = Len(TxtAnp)
    DoEvents
    TxtAnp.BackColor = &H80000016
End Sub
Private Sub TxtAnp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAnp_KeyPress(KeyAscii As Integer)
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
Private Sub TxtAnp_LostFocus()
    MensStatusBar ""
    TxtAnp.BackColor = &H80000005
    If Len(TxtAnp) <> 0 Then
        TxtAnp = MFormat(TxtAnp, "#########")
    End If
    If MVal(TxtAnp) = 0 Then TxtAnp = ""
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
    If TxtCodigo = "" Then Exit Sub
    If ColunaMovSel = "" Then ColunaMovSel = "Data"
    If TxtGridMov(0) = "" Then
        TxtGridMov(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para as Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção"
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtGridMov(0) = "" Then TxtGridMov(0).SetFocus: Exit Sub
    If TxtGridMov(1) = "" Then TxtGridMov(1).SetFocus: Exit Sub
    If TxtGridMov(2) = "" Then TxtGridMov(2).SetFocus: Exit Sub
    If TxtGridMov(3) = "" Then TxtGridMov(3).SetFocus: Exit Sub
    If TxtGridMov(4) = "" Then TxtGridMov(4).SetFocus: Exit Sub
    If TxtGridMov(5) = "" Then TxtGridMov(5).SetFocus: Exit Sub
    If TxtGridMov(6) = "" Then TxtGridMov(6).SetFocus: Exit Sub
    If TxtGridMov(7) = "" Then TxtGridMov(7).SetFocus: Exit Sub
    If TxtGridMov(8) = "" Then TxtGridMov(8).SetFocus: Exit Sub
    If TxtGridMov(9) = "" Then TxtGridMov(9).SetFocus: Exit Sub
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE CombCombustivelMovTmp " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Data = " + MSqlDat(TxtGridMov(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 1 Then
        '************************************************************************************************************************
        AjustarSaldo (CDate(TxtGridMov(0)))
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If Index = 0 Then
        SQL = "INSERT INTO CombCombustivelMovTmp (" + Chr(13)
        SQL = SQL + " Empresa" + ", " + Chr(13)
        SQL = SQL + " Codigo" + ", " + Chr(13)
        SQL = SQL + " Data" + ", " + Chr(13)
        SQL = SQL + " Inicial" + ", " + Chr(13)
        SQL = SQL + " Diferenca" + ", " + Chr(13)
        SQL = SQL + " Entradas" + ", " + Chr(13)
        SQL = SQL + " Disponivel" + ", " + Chr(13)
        SQL = SQL + " Saidas" + ", " + Chr(13)
        SQL = SQL + " Escritural" + ", " + Chr(13)
        SQL = SQL + " Perda" + ", " + Chr(13)
        SQL = SQL + " Ganho" + ", " + Chr(13)
        SQL = SQL + " Final" + ") " + Chr(13)
        SQL = SQL + " VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
        SQL = SQL + MSqlDat(TxtGridMov(0)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMov(1)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMov(2)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMov(3)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMov(4)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMov(5)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMov(6)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMov(7)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMov(8)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMov(9)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        AjustarSaldo (CDate(TxtGridMov(0)) + 1)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    DisplayMov
    '****************************************************************************************************************************
    For A = 0 To 9
        TxtGridMov(A) = ""
    Next A
    TxtGridMov(0).SetFocus
End Sub
Private Sub DisplayMov()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " CombCombustivelMovTmp.Data As " + DBGridMov.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CombCombustivelMovTmp.Inicial As " + DBGridMov.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CombCombustivelMovTmp.Diferenca As " + DBGridMov.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CombCombustivelMovTmp.Entradas As " + DBGridMov.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " CombCombustivelMovTmp.Disponivel As " + DBGridMov.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " CombCombustivelMovTmp.Saidas As " + DBGridMov.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " CombCombustivelMovTmp.Escritural As " + DBGridMov.Columns(6).DataField + " , " + Chr(13)
    SQL = SQL + " CombCombustivelMovTmp.Perda As " + DBGridMov.Columns(7).DataField + " , " + Chr(13)
    SQL = SQL + " CombCombustivelMovTmp.Ganho As " + DBGridMov.Columns(8).DataField + " , " + Chr(13)
    SQL = SQL + " CombCombustivelMovTmp.Final As " + DBGridMov.Columns(9).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  CombCombustivelMovTmp" + Chr(13)
    SQL = SQL + " ORDER BY CombCombustivelMovTmp.Data"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCombCombustivelMov.Close
    On Error GoTo 0
    TblGridCombCombustivelMov.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridMov.DataSource = TblGridCombCombustivelMov
    If Not (TblGridCombCombustivelMov.EOF) Then TblGridCombCombustivelMov.MoveLast
    '****************************************************************************************************************************
    CmdMovScroll.Min = 1
    If TblGridCombCombustivelMov.RecordCount > 2 Then
        CmdMovScroll.Max = TblGridCombCombustivelMov.RecordCount
    Else
        CmdMovScroll.Max = 2
    End If
    CmdMovScroll.Value = CmdMovScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdMovFirst_Click()
    On Error Resume Next
    If Not (TblGridCombCombustivelMov.EOF) Then TblGridCombCombustivelMov.MoveFirst
    CmdMovFirst.SetFocus
    '****************************************************************************************************************************
    CmdMovScroll.Min = 1
    CmdMovScroll.Value = 1
    CmdMovDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdMovPrevious_Click()
    On Error Resume Next
    If Not TblGridCombCombustivelMov.BOF Then TblGridCombCombustivelMov.MovePrevious
    If DBGridMov.Row < 0 Then TblGridCombCombustivelMov.MoveFirst
    CmdMovPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdMovScroll.Value > CmdMovScroll.Min Then CmdMovScroll.Value = CmdMovScroll.Value - 1
    CmdMovDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdMovNext_Click()
    On Error Resume Next
    If Not TblGridCombCombustivelMov.EOF Then TblGridCombCombustivelMov.MoveNext
    If DBGridMov.Row < 0 Then TblGridCombCombustivelMov.MoveLast
    CmdMovNext.SetFocus
    '****************************************************************************************************************************
    If CmdMovScroll.Value < CmdMovScroll.Max Then CmdMovScroll.Value = CmdMovScroll.Value + 1
    CmdMovDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdMovLast_Click()
    On Error Resume Next
    If Not (TblGridCombCombustivelMov.EOF) Then TblGridCombCombustivelMov.MoveLast
    CmdMovLast.SetFocus
    '****************************************************************************************************************************
    CmdMovScroll.Min = 1
    CmdMovScroll.Value = CmdMovScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdMovScroll_Scroll()
    On Error Resume Next
    If Not (TblGridCombCombustivelMov.EOF) Then TblGridCombCombustivelMov.MoveFirst
    For A = 1 To CmdMovScroll.Value - 1
        If Not TblGridCombCombustivelMov.EOF Then TblGridCombCombustivelMov.MoveNext
    Next A
    If DBGridMov.Row < 0 Then TblGridCombCombustivelMov.MoveLast
    CmdMovDisp
End Sub
Private Sub CmdMovDisp()
    On Error Resume Next
    ColunaMovSel = DBGridMov.Columns(DBGridMov.SelStartCol).DataField
    CmdMov(2).ToolTipText = "Classificar por " + ColunaMovSel
    On Error Resume Next
    For A = 0 To 9
        TxtGridMov(A) = DBGridMov.Columns(A)
    Next A
End Sub
Private Sub DBGridMov_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaMovSel = DBGridMov.Columns(DBGridMov.SelStartCol).DataField
    CmdMov(2).ToolTipText = "Classificar por " + ColunaMovSel
    On Error Resume Next
    For A = 0 To 9
        TxtGridMov(A) = DBGridMov.Columns(A)
    Next A
    TxtGridMov(0).SetFocus
End Sub
Private Sub TxtGridMov_GotFocus(Index As Integer)
    TxtGridMov(Index).SelStart = 0
    TxtGridMov(Index).SelLength = Len(TxtGridMov(Index))
    TxtGridMov(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridMov(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollMov.Value = ScrollPosicao
    FraMovNavega.Left = -ScrollMov.Value
End Sub
Private Sub TxtGridMov_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridMov_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridMov(0) <> "" Then TxtGridMov(2).SetFocus: Exit Sub
        If Index = 3 Then TxtGridMov(5).SetFocus: Exit Sub
        If Index = 5 Then TxtGridMov(7).SetFocus: Exit Sub
        If Index = 0 And TxtGridMov(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 8 Then
            CmdMov(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 0 Then
        If KeyAscii = Asc("/") Then Exit Sub
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
    If Index <> 0 Then
         If Index = 2 And KeyAscii = Asc("-") Then Exit Sub
         If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
         If KeyAscii = Asc(",") Then Exit Sub
         If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
     End If
End Sub
Private Sub TxtGridMov_LostFocus(Index As Integer)
    Dim Masc(9) As String
    Masc(0) = "##/##/####"              'Data
    Masc(1) = "9999999#.###"            'Inicial
    Masc(2) = "9999999#.###"            'Diferenca
    Masc(3) = "9999999#.###"            'Entradas
    Masc(4) = "9999999#.###"            'Disponivel
    Masc(5) = "9999999#.###"            'Saidas
    Masc(6) = "9999999#.###"            'Escritural
    Masc(7) = "9999999#.###"            'Perda
    Masc(8) = "9999999#.###"            'Ganho
    Masc(9) = "9999999#,###"            'Final
    TxtGridMov(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridMov(0) = "" And FocoPoint = False Then
        For A = 0 To 9
            TxtGridMov(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridMov(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridMov(Index): Mascara: TxtGridMov(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " CombCombustivelMovTmp.Data As " + DBGridMov.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CombCombustivelMovTmp.Inicial As " + DBGridMov.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CombCombustivelMovTmp.Diferenca As " + DBGridMov.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " CombCombustivelMovTmp.Entradas As " + DBGridMov.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " CombCombustivelMovTmp.Disponivel As " + DBGridMov.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " CombCombustivelMovTmp.Saidas As " + DBGridMov.Columns(5).DataField + " , " + Chr(13)
            SQL = SQL + " CombCombustivelMovTmp.Escritural As " + DBGridMov.Columns(6).DataField + " , " + Chr(13)
            SQL = SQL + " CombCombustivelMovTmp.Perda As " + DBGridMov.Columns(7).DataField + " , " + Chr(13)
            SQL = SQL + " CombCombustivelMovTmp.Ganho As " + DBGridMov.Columns(8).DataField + " , " + Chr(13)
            SQL = SQL + " CombCombustivelMovTmp.Final As " + DBGridMov.Columns(9).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  CombCombustivelMovTmp" + Chr(13)
            SQL = SQL + " WHERE CombCombustivelMovTmp.Data = " + MSqlDat(TxtGridMov(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 9
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridMov(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridMov(A): Mascara: TxtGridMov(A) = MascRet
                        End If
                    Else
                        TxtGridMov(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
        If Index = 0 Then
           GoSub BuscarInicial
        End If
        If Index = 2 Or Index = 5 Or Index = 7 Or Index = 8 Then
           GoSub AjusteValores
        End If
    End If
    Exit Sub
'********************************************************************************************************************************
BuscarInicial:
'********************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " CombCombustivelMovTmp.Final" + Chr(13)
    SQL = SQL + " FROM  CombCombustivelMovTmp" + Chr(13)
    SQL = SQL + " WHERE CombCombustivelMovTmp.Data IN(" + Chr(13)
    SQL = SQL + "                                     SELECT MAX(Data) " + Chr(13)
    SQL = SQL + "                                     FROM  CombCombustivelMovTmp" + Chr(13)
    SQL = SQL + "                                     WHERE CombCombustivelMovTmp.Data <" + MSqlDat(TxtGridMov(0)) + Chr(13)
    SQL = SQL + "                                     )" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    MascMsg = "": MascTip = Masc(1)
    If Not (TblCons.EOF) Then
       MascCpo = TblCons("Final"): Mascara: TxtGridMov(1) = MascRet
       TxtGridMov(1).Locked = True
    Else
       MascCpo = 0: Mascara: TxtGridMov(1) = MascRet
       TxtGridMov(1).Locked = False
       TxtGridMov(1).SetFocus
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
AjusteValores:
'********************************************************************************************************************************
    Inicial = MVal(TxtGridMov(1))
    Diferenca = MVal(TxtGridMov(2))
    Entradas = MVal(TxtGridMov(3))
    Disponivel = Inicial - Diferenca + Entradas
    Saidas = MVal(TxtGridMov(5))
    Escritural = Disponivel - Saidas
    Perda = MVal(TxtGridMov(7))
    Ganho = MVal(TxtGridMov(8))
    Final = Escritural - Perda + Ganho
    '****************************************************************************************************************************
    MascMsg = "": MascTip = Masc(1)
    '****************************************************************************************************************************
    MascCpo = Inicial: Mascara: TxtGridMov(1) = MascRet
    MascCpo = Diferenca: Mascara: TxtGridMov(2) = MascRet
    MascCpo = Entradas: Mascara: TxtGridMov(3) = MascRet
    MascCpo = Disponivel: Mascara: TxtGridMov(4) = MascRet
    MascCpo = Saidas: Mascara: TxtGridMov(5) = MascRet
    MascCpo = Escritural: Mascara: TxtGridMov(6) = MascRet
    MascCpo = Perda: Mascara: TxtGridMov(7) = MascRet
    MascCpo = Ganho: Mascara: TxtGridMov(8) = MascRet
    MascCpo = Final: Mascara: TxtGridMov(9) = MascRet
    '****************************************************************************************************************************
    Return
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub CmdBuscar_Click()
    '****************************************************************************************************************************
    For A = 0 To 9
        TxtGridMov(A) = ""
    Next A
    '****************************************************************************************************************************
    TxtDatMin = Format(MDataPri(TblWorkEmp("Data")), "DD/MM/YYYY")
    TxtDatMax = Format(MDataUlt(TblWorkEmp("Data")), "DD/MM/YYYY")
    FraData.Visible = True
    '****************************************************************************************************************************
    TxtDatMin.SetFocus
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub ImportarGeral()
    '****************************************************************************************************************************
    TxtDatGeralMin = Format(MDataPri(TblWorkEmp("Data")), "DD/MM/YYYY")
    TxtDatGeralMax = Format(MDataUlt(TblWorkEmp("Data")), "DD/MM/YYYY")
    '****************************************************************************************************************************
    FraImportarGeral.Visible = True
    '****************************************************************************************************************************
    TxtDatGeralMin.SetFocus
    '****************************************************************************************************************************
 End Sub
'*********************************************************************************************************************************
Private Sub CmdImpGeral_Click(Index As Integer)
    If Index = 0 Then
        '************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        SQL = "SELECT Codigo FROM CombCombustivel"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        SQL = SQL + " ORDER BY Empresa"
        Set TblCombCombustivel = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Termometro2.Min = 0
        Termometro2.Value = 0
        Termometro2.Max = PSqlCount(SQL)
        Termometro2.Visible = True
        '************************************************************************************************************************
        If Not (TblCombCombustivel.EOF) Then
            '********************************************************************************************************************
            TblCombCombustivel.MoveFirst
            '********************************************************************************************************************
            While Not (TblCombCombustivel.EOF)
                '****************************************************************************************************************
                Termometro2.Value = Termometro2.Value + 1
                '****************************************************************************************************************
                Opcao = "A"
                Gravar.Caption = "&Alterar"
                '****************************************************************************************************************
                Screen.MousePointer = vbHourglass
                '****************************************************************************************************************
                TxtCodigo = TblCombCombustivel("Codigo")
                '****************************************************************************************************************
                Ler_Tabela
                '****************************************************************************************************************
                TxtDatMin = TxtDatGeralMin
                TxtDatMax = TxtDatGeralMax
                '****************************************************************************************************************
                Importar
                '****************************************************************************************************************
                Gravar_Tabela
                '****************************************************************************************************************
                TblCombCombustivel.MoveNext
                '****************************************************************************************************************
            Wend
            '********************************************************************************************************************
        End If
        '************************************************************************************************************************
        Set TblCombCombustivel = Nothing
        '************************************************************************************************************************
        Screen.MousePointer = 0
        '************************************************************************************************************************
        Limpa_Campos
        Ativa_Botao
        '************************************************************************************************************************
        FraImportarGeral.Visible = False
        '************************************************************************************************************************
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Index = 1 Then
        Limpa_Campos
        Ativa_Botao
        '************************************************************************************************************************
        FraImportarGeral.Visible = False
        '************************************************************************************************************************
        Exit Sub
    End If
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub TxtDatGeralMin_GotFocus()
    TxtDatGeralMin.SelStart = 0
    TxtDatGeralMin.SelLength = Len(TxtDatGeralMin)
End Sub
Private Sub TxtDatGeralMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatGeralMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtDatGeralMin_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtDatGeralMin: Mascara: TxtDatGeralMin = MascRet
End Sub
Private Sub TxtDatGeralMax_GotFocus()
    TxtDatGeralMax.SelStart = 0
    TxtDatGeralMax.SelLength = Len(TxtDatGeralMax)
End Sub
Private Sub TxtDatGeralMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatGeralMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtDatGeralMax_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtDatGeralMax: Mascara: TxtDatGeralMax = MascRet
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub TxtDatMin_GotFocus()
    TxtDatMin.SelStart = 0
    TxtDatMin.SelLength = Len(TxtDatMin)
End Sub
Private Sub TxtDatMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtDatMin_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtDatMin: Mascara: TxtDatMin = MascRet
End Sub
Private Sub TxtDatMax_GotFocus()
    TxtDatMax.SelStart = 0
    TxtDatMax.SelLength = Len(TxtDatMax)
End Sub
Private Sub TxtDatMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtDatMax_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtDatMax: Mascara: TxtDatMax = MascRet
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub CmdImp_Click(Index As Integer)
    If Index = 0 Then Importar: FraData.Visible = False: CmdMov(0).SetFocus: Exit Sub
    If Index = 1 Then FraData.Visible = False: CmdMov(0).SetFocus: Exit Sub
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub Importar()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '********************************************* SELECIONANDO AJUSTE *********************************************************
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CombCombustivelMovAjusTmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL) + Chr(13)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".CombCombustivelMovAjusTmp AS" + Chr(13)
    SQL = SQL + " SELECT * FROM CombCombustivelMovTmp" + Chr(13)
    SQL = SQL + " WHERE  Data " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
    SQL = SQL + " AND    NVL(Diferenca, 0) <> 0" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE CombCombustivelMovTmp" + Chr(13)
    SQL = SQL + " WHERE  Data " + MSqlDatBt(TxtDatMin, TxtDatMax)
    AbreTabela.SqlSELECT (SQL) + Chr(13)
    '****************************************************************************************************************************
    '********************************************* ANALISAR ENTRADAS ************************************************************
    '*****************************************************************************************************************************************
    SQL = "SELECT G.Data,SUM(I.Quantidade * I.Embalagem) AS Entradas" + Chr(13)
    SQL = SQL + " FROM EstGems G," + Chr(13)
    SQL = SQL + "      EstGemsItem I" + Chr(13)
    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.Data " + MSqlDatBt(TxtDatMin, TxtDatMax)
    SQL = SQL + " AND   G.TipoGems = " + MSqlStr("1") + Chr(13)
    SQL = SQL + " AND   I.Produto IN (SELECT Codigo FROM CadProduto WHERE ANP IS NOT NULL)" + Chr(13)
    SQL = SQL + " AND   I.Produto = " + MSqlStr(TxtProduto)
    SQL = SQL + " GROUP BY G.Data" + Chr(13)
    '****************************************************************************************************************************
    Set TblConsEnt = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    If Not (TblConsEnt.EOF) Then
        '************************************************************************************************************************
        TblConsEnt.MoveFirst
        '************************************************************************************************************************
        While Not (TblConsEnt.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            '********************************************************************************************************************
            Data = TblConsEnt("Data")
            Entradas = TblConsEnt("Entradas")
            '********************************************************************************************************************
            SQL = "INSERT INTO CombCombustivelMovTmp (" + Chr(13)
            SQL = SQL + " Empresa" + ", " + Chr(13)
            SQL = SQL + " Codigo" + ", " + Chr(13)
            SQL = SQL + " Data" + ", " + Chr(13)
            SQL = SQL + " Inicial" + ", " + Chr(13)
            SQL = SQL + " Entradas" + ", " + Chr(13)
            SQL = SQL + " Disponivel" + ", " + Chr(13)
            SQL = SQL + " Saidas" + ", " + Chr(13)
            SQL = SQL + " Escritural" + ", " + Chr(13)
            SQL = SQL + " Perda" + ", " + Chr(13)
            SQL = SQL + " Ganho" + ", " + Chr(13)
            SQL = SQL + " Final" + ") " + Chr(13)
            SQL = SQL + " VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
            SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
            SQL = SQL + MSqlDat(Data) + ", " + Chr(13)
            SQL = SQL + MSqlNum(0) + ", " + Chr(13)
            SQL = SQL + MSqlNum(Entradas) + ", " + Chr(13)
            SQL = SQL + MSqlNum(0) + ", " + Chr(13)
            SQL = SQL + MSqlNum(0) + ", " + Chr(13)
            SQL = SQL + MSqlNum(0) + ", " + Chr(13)
            SQL = SQL + MSqlNum(0) + ", " + Chr(13)
            SQL = SQL + MSqlNum(0) + ", " + Chr(13)
            SQL = SQL + MSqlNum(0) + ") " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblConsEnt.MoveNext
            '********************************************************************************************************************
        Wend
    End If
    '****************************************************************************************************************************
    Set TblConsEnt = Nothing
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    '********************************************* ANALISAR SAIDAS **************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT  V.Data,SUM(I.Quantidade) AS Saidas" + Chr(13)
    SQL = SQL + " FROM VendaEcf V," + Chr(13)
    SQL = SQL + "      VendaEcfProd I" + Chr(13)
    SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   V.Data " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
    SQL = SQL + " AND   I.Produto IN (SELECT Codigo FROM CadProduto WHERE ANP IS NOT NULL)" + Chr(13)
    SQL = SQL + " AND   I.Produto = " + MSqlStr(TxtProduto)
    SQL = SQL + " GROUP BY V.Data" + Chr(13)
    '****************************************************************************************************************************
    Set TblConsSai = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    If Not (TblConsSai.EOF) Then
        '************************************************************************************************************************
        TblConsSai.MoveFirst
        '************************************************************************************************************************
        While Not (TblConsSai.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            '********************************************************************************************************************
            Data = TblConsSai("Data")
            Saidas = TblConsSai("Saidas")
            '********************************************************************************************************************
            SQL = "SELECT Data"
            SQL = SQL + " FROM CombCombustivelMovTmp" + Chr(13)
            SQL = SQL + " WHERE Data = " + MSqlDat(Data)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                SQL = "UPDATE CombCombustivelMovTmp SET " + Chr(13)
                SQL = SQL + " Saidas = " + MSqlNum(Saidas) + Chr(13)
                SQL = SQL + " WHERE Data = " + MSqlDat(Data)
                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = "INSERT INTO CombCombustivelMovTmp (" + Chr(13)
                SQL = SQL + " Empresa" + ", " + Chr(13)
                SQL = SQL + " Codigo" + ", " + Chr(13)
                SQL = SQL + " Data" + ", " + Chr(13)
                SQL = SQL + " Inicial" + ", " + Chr(13)
                SQL = SQL + " Entradas" + ", " + Chr(13)
                SQL = SQL + " Disponivel" + ", " + Chr(13)
                SQL = SQL + " Saidas" + ", " + Chr(13)
                SQL = SQL + " Escritural" + ", " + Chr(13)
                SQL = SQL + " Perda" + ", " + Chr(13)
                SQL = SQL + " Ganho" + ", " + Chr(13)
                SQL = SQL + " Final" + ") " + Chr(13)
                SQL = SQL + " VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
                SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
                SQL = SQL + MSqlDat(Data) + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                SQL = SQL + MSqlNum(Saidas) + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ") " + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
            '********************************************************************************************************************
            TblConsSai.MoveNext
            '********************************************************************************************************************
        Wend
    End If
    '****************************************************************************************************************************
    Set TblConsSai = Nothing
    '****************************************************************************************************************************
    '********************************************* DESCARREGANDO AJUSTE *********************************************************
    '****************************************************************************************************************************
    SQL = "SELECT  *" + Chr(13)
    SQL = SQL + " FROM  " + UsuarioOracle + ".CombCombustivelMovAjusTmp"
    '****************************************************************************************************************************
    Set TblConsAjus = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    If Not (TblConsAjus.EOF) Then
        '************************************************************************************************************************
        TblConsAjus.MoveFirst
        '************************************************************************************************************************
        While Not (TblConsAjus.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            '********************************************************************************************************************
            Empresa = TblConsAjus("Empresa")
            Codigo = TblConsAjus("Codigo")
            Data = TblConsAjus("Data")
            Diferenca = TblConsAjus("Diferenca")
            '********************************************************************************************************************
            SQL = "UPDATE CombCombustivelMovTmp SET" + Chr(13)
            SQL = SQL + " Diferenca = " + MSqlNum(Diferenca) + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa)
            SQL = SQL + " AND   Codigo = " + MSqlStr(Codigo)
            SQL = SQL + " AND   Data = " + MSqlDat(Data)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblConsAjus.MoveNext
            '************************************************************************************************************************
        Wend
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    Set TblConsAjus = Nothing
    '****************************************************************************************************************************
    '********************************************* AJUSTAR SALDO ****************************************************************
    '****************************************************************************************************************************
    AjustarSaldo (TxtDatMin)
    '****************************************************************************************************************************

    '****************************************************************************************************************************
    '********************************************* AJUSTAR SALDO ****************************************************************
    '****************************************************************************************************************************
    AjustarSaldo (TxtDatMin)
    '****************************************************************************************************************************
    '********************************************* GRAVANDO *********************************************************************
    '****************************************************************************************************************************
   'Gravar_Tabela
    '****************************************************************************************************************************
    '********************************************* DISPLAY **********************************************************************
    '****************************************************************************************************************************
    DisplayMov
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub AjustarSaldo(Data As Date)
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " Final" + Chr(13)
    SQL = SQL + " FROM  CombCombustivelMovTmp" + Chr(13)
    SQL = SQL + " WHERE Data IN(" + Chr(13)
    SQL = SQL + "               SELECT MAX(Data) " + Chr(13)
    SQL = SQL + "               FROM  CombCombustivelMovTmp" + Chr(13)
    SQL = SQL + "               WHERE Data <" + MSqlDat(Data) + Chr(13)
    SQL = SQL + "              )" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       Final = TblCons("Final")
    Else
       Final = 0
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT ROWID AS PosROWID,Data,Diferenca,Entradas,Saidas,Perda,Ganho FROM CombCombustivelMovTmp" + Chr(13)
    SQL = SQL + " WHERE Data >= " + MSqlDat(Data) + Chr(13)
    SQL = SQL + " ORDER BY Data"
    '****************************************************************************************************************************
    Set TblConsAjus = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblConsAjus = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsAjus.EOF) Then
        TblConsAjus.MoveFirst
        While Not (TblConsAjus.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            '********************************************************************************************************************
            Inicial = Final
            Diferenca = MVal(TblConsAjus("Diferenca"))
            Entradas = TblConsAjus("Entradas")
            Disponivel = Inicial - Diferenca + Entradas
            Saidas = TblConsAjus("Saidas")
            Escritural = Disponivel - Saidas
            Perda = TblConsAjus("Perda")
            Ganho = TblConsAjus("Ganho")
            Final = Escritural - Perda + Ganho
            '********************************************************************************************************************
            SQL = " UPDATE CombCombustivelMovTmp SET" + Chr(13)
            SQL = SQL + " Inicial = " + MSqlNum(Inicial) + "," + Chr(13)
            SQL = SQL + " Diferenca = " + MSqlNum(Diferenca) + "," + Chr(13)
            SQL = SQL + " Entradas = " + MSqlNum(Entradas) + "," + Chr(13)
            SQL = SQL + " Disponivel = " + MSqlNum(Disponivel) + "," + Chr(13)
            SQL = SQL + " Saidas = " + MSqlNum(Saidas) + "," + Chr(13)
            SQL = SQL + " Escritural = " + MSqlNum(Escritural) + "," + Chr(13)
            SQL = SQL + " Perda = " + MSqlNum(Perda) + "," + Chr(13)
            SQL = SQL + " Ganho = " + MSqlNum(Ganho) + "," + Chr(13)
            SQL = SQL + " Final = " + MSqlNum(Final) + " " + Chr(13)
            SQL = SQL + " WHERE ROWID =" + MSqlStr(TblConsAjus("PosROWID"))
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblConsAjus.MoveNext
            '********************************************************************************************************************
        Wend
    End If
    '****************************************************************************************************************************
    Set TblConsAjus = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

