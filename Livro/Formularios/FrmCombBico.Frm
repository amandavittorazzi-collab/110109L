VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmCombBico 
   Caption         =   "Cadastro de Bicos de Combustíveis"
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
   Icon            =   "FrmCombBico.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FrmPrincipal 
      Height          =   5925
      Left            =   30
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.Frame FraImportarGeral 
         Height          =   5950
         Left            =   11010
         TabIndex        =   63
         Top             =   5610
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
            Picture         =   "FrmCombBico.frx":08CA
            FillStyle       =   1
            Value           =   50
            FillAppearance  =   1
            CaptionStyle    =   1
         End
         Begin Threed.SSFrame FraDataGeral 
            Height          =   540
            Left            =   2880
            TabIndex        =   65
            Top             =   4980
            Width           =   5205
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
            Begin VB.CommandButton CmdImpGeral 
               Height          =   320
               Index           =   0
               Left            =   4410
               Picture         =   "FrmCombBico.frx":08E6
               Style           =   1  'Graphical
               TabIndex        =   70
               ToolTipText     =   "Importar"
               Top             =   150
               Width           =   320
            End
            Begin VB.CommandButton CmdImpGeral 
               Height          =   320
               Index           =   1
               Left            =   4725
               Picture         =   "FrmCombBico.frx":11B0
               Style           =   1  'Graphical
               TabIndex        =   71
               ToolTipText     =   "Cancelar"
               Top             =   150
               Width           =   320
            End
            Begin VB.TextBox TxtDatGeralMax 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   2900
               MaxLength       =   10
               TabIndex        =   69
               Top             =   200
               Width           =   1400
            End
            Begin VB.TextBox TxtDatGeralMin 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1200
               MaxLength       =   10
               TabIndex        =   67
               Top             =   200
               Width           =   1400
            End
            Begin VB.Label LblPeriodoAGeral 
               AutoSize        =   -1  'True
               Caption         =   "A"
               Height          =   210
               Left            =   2700
               TabIndex        =   68
               Top             =   195
               Width           =   120
            End
            Begin VB.Label LblPeriodoGeral 
               AutoSize        =   -1  'True
               Caption         =   "Período  :"
               Height          =   210
               Left            =   240
               TabIndex        =   66
               Top             =   210
               Width           =   675
            End
         End
         Begin VB.Image Image2 
            BorderStyle     =   1  'Fixed Single
            Height          =   2505
            Left            =   4440
            Picture         =   "FrmCombBico.frx":1A7A
            Stretch         =   -1  'True
            Top             =   1530
            Width           =   2505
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
            TabIndex        =   64
            Top             =   180
            Width           =   10185
         End
      End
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
         Tab             =   1
         TabsPerRow      =   2
         TabHeight       =   520
         TabCaption(0)   =   "Cadastro"
         TabPicture(0)   =   "FrmCombBico.frx":2EB4
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "FraPrincipalCadastro"
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Movimentação e Intervenção"
         TabPicture(1)   =   "FrmCombBico.frx":2ED0
         Tab(1).ControlEnabled=   -1  'True
         Tab(1).Control(0)=   "FraPrincipalIntervencao"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).ControlCount=   1
         Begin VB.Frame FraPrincipalIntervencao 
            Height          =   4000
            Left            =   120
            TabIndex        =   11
            Top             =   350
            Width           =   11000
            Begin VB.Frame FraIntervercaoPrincipal 
               Caption         =   "FraIntervercaoPrincipal"
               Height          =   3105
               Left            =   250
               TabIndex        =   12
               Top             =   450
               Width           =   10500
               Begin VB.Frame FraIntervercao 
                  Caption         =   "FraIntervercao"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   13
                  Top             =   150
                  Width           =   10300
                  Begin VB.CheckBox ChkMovimento 
                     Caption         =   "Visualizar apenas Movimento"
                     BeginProperty Font 
                        Name            =   "Arial"
                        Size            =   6.75
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     ForeColor       =   &H00C000C0&
                     Height          =   180
                     Left            =   1770
                     TabIndex        =   62
                     Top             =   2190
                     Width           =   2500
                  End
                  Begin VB.CommandButton CmdIntervercaoLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCombBico.frx":2EEC
                     Style           =   1  'Graphical
                     TabIndex        =   35
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdIntervercaoNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCombBico.frx":37B6
                     Style           =   1  'Graphical
                     TabIndex        =   34
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdIntervercaoPrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCombBico.frx":4080
                     Style           =   1  'Graphical
                     TabIndex        =   33
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdIntervercaoFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmCombBico.frx":494A
                     Style           =   1  'Graphical
                     TabIndex        =   32
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.Frame FraIntervercaoBase 
                     Caption         =   "FraIntervercaoBase"
                     Height          =   2100
                     Left            =   680
                     TabIndex        =   14
                     Top             =   120
                     Width           =   9500
                     Begin VB.Frame FraIntervercaoDados 
                        Caption         =   "                                                                                           FraIntervercaoDados"
                        Height          =   500
                        Left            =   200
                        TabIndex        =   17
                        Top             =   1500
                        Width           =   13300
                        Begin VB.TextBox TxtGridIntervercao 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   10
                           Left            =   3210
                           Locked          =   -1  'True
                           TabIndex        =   28
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridIntervercao 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   360
                           TabIndex        =   18
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridIntervercao 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           TabIndex        =   19
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridIntervercao 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   2
                           Left            =   930
                           TabIndex        =   20
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridIntervercao 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   3
                           Left            =   1215
                           Locked          =   -1  'True
                           TabIndex        =   21
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridIntervercao 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   4
                           Left            =   1500
                           TabIndex        =   22
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridIntervercao 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   5
                           Left            =   1785
                           TabIndex        =   23
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridIntervercao 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   6
                           Left            =   2070
                           TabIndex        =   24
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridIntervercao 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   7
                           Left            =   2355
                           TabIndex        =   25
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridIntervercao 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   8
                           Left            =   2640
                           TabIndex        =   26
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridIntervercao 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   9
                           Left            =   2925
                           Locked          =   -1  'True
                           TabIndex        =   27
                           Top             =   0
                           Width           =   280
                        End
                     End
                     Begin VB.Frame FraIntervercaoNavega 
                        Caption         =   "FraIntervercaoNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   15
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridIntervercao 
                           Bindings        =   "FrmCombBico.frx":5214
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   16
                           Top             =   250
                           Width           =   26000
                           _ExtentX        =   45852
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
                              DataField       =   "Intervencao"
                              Caption         =   "Núm.Intervenção"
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
                              DataField       =   "Motivo"
                              Caption         =   "Motivo"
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
                              DataField       =   "Interventor"
                              Caption         =   "Razão Social do Interventor"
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
                              DataField       =   "Cnpj"
                              Caption         =   "Cnpj"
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
                              DataField       =   "Cpf"
                              Caption         =   "Cpf"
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
                           BeginProperty Column07 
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
                           BeginProperty Column08 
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
                           BeginProperty Column09 
                              DataField       =   "Afericao"
                              Caption         =   "Aferição"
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
                              DataField       =   "Vendas"
                              Caption         =   "Vendas"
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
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1305,071
                              EndProperty
                              BeginProperty Column02 
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   4995,213
                              EndProperty
                              BeginProperty Column03 
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   3000,189
                              EndProperty
                              BeginProperty Column04 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1395,213
                              EndProperty
                              BeginProperty Column05 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1094,74
                              EndProperty
                              BeginProperty Column06 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1200,189
                              EndProperty
                              BeginProperty Column07 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1200,189
                              EndProperty
                              BeginProperty Column08 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1200,189
                              EndProperty
                              BeginProperty Column09 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1200,189
                              EndProperty
                              BeginProperty Column10 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1200,189
                              EndProperty
                           EndProperty
                        End
                     End
                  End
                  Begin VB.Frame FraIntervercaoBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   29
                     Top             =   2300
                     Width           =   1300
                     Begin Threed.SSCommand CmdIntervercao 
                        Height          =   300
                        Index           =   0
                        Left            =   0
                        TabIndex        =   30
                        ToolTipText     =   "Incluir/Alterar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmCombBico.frx":522C
                     End
                     Begin Threed.SSCommand CmdIntervercao 
                        Height          =   300
                        Index           =   1
                        Left            =   300
                        TabIndex        =   31
                        ToolTipText     =   "Excluir"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmCombBico.frx":5546
                     End
                  End
                  Begin VB.HScrollBar ScrollIntervercao 
                     Height          =   255
                     LargeChange     =   1100
                     Left            =   2700
                     Max             =   6010
                     SmallChange     =   600
                     TabIndex        =   53
                     Top             =   2340
                     Width           =   7400
                  End
                  Begin MSComctlLib.Slider CmdIntervercaoScroll 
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
                  Begin Threed.SSCommand CmdBuscar 
                     Height          =   570
                     Left            =   60
                     TabIndex        =   54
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
                     Picture         =   "FrmCombBico.frx":56A0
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
               Picture         =   "FrmCombBico.frx":5F7A
               FillStyle       =   1
               Value           =   50
               FillAppearance  =   1
               CaptionStyle    =   1
            End
            Begin Threed.SSFrame FraData 
               Height          =   540
               Left            =   250
               TabIndex        =   55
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
               Begin VB.TextBox TxtDatMin 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   1200
                  MaxLength       =   10
                  TabIndex        =   59
                  Top             =   200
                  Width           =   1400
               End
               Begin VB.TextBox TxtDatMax 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   2900
                  MaxLength       =   10
                  TabIndex        =   58
                  Top             =   200
                  Width           =   1400
               End
               Begin VB.CommandButton CmdImp 
                  Height          =   320
                  Index           =   1
                  Left            =   4725
                  Picture         =   "FrmCombBico.frx":5F96
                  Style           =   1  'Graphical
                  TabIndex        =   57
                  ToolTipText     =   "Cancelar"
                  Top             =   150
                  Width           =   320
               End
               Begin VB.CommandButton CmdImp 
                  Height          =   320
                  Index           =   0
                  Left            =   4410
                  Picture         =   "FrmCombBico.frx":6860
                  Style           =   1  'Graphical
                  TabIndex        =   56
                  ToolTipText     =   "Importar"
                  Top             =   150
                  Width           =   320
               End
               Begin VB.Label LblPeriodo 
                  AutoSize        =   -1  'True
                  Caption         =   "Período  :"
                  Height          =   210
                  Left            =   240
                  TabIndex        =   61
                  Top             =   210
                  Width           =   675
               End
               Begin VB.Label LblPeriodoA 
                  AutoSize        =   -1  'True
                  Caption         =   "A"
                  Height          =   210
                  Left            =   2700
                  TabIndex        =   60
                  Top             =   195
                  Width           =   120
               End
            End
         End
         Begin VB.Frame FraPrincipalCadastro 
            Height          =   4000
            Left            =   -74880
            TabIndex        =   2
            Top             =   350
            Width           =   11000
            Begin VB.TextBox TxtBomba 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1575
               MaxLength       =   2
               TabIndex        =   5
               Top             =   1605
               Width           =   420
            End
            Begin VB.TextBox TxtEmpresa 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   3500
               MaxLength       =   2
               TabIndex        =   51
               Top             =   1200
               Width           =   420
            End
            Begin VB.TextBox TxtCodigo 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1575
               MaxLength       =   2
               TabIndex        =   3
               Top             =   1200
               Width           =   420
            End
            Begin VB.TextBox TxtTanque 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1575
               MaxLength       =   2
               TabIndex        =   8
               Top             =   1995
               Width           =   420
            End
            Begin VB.Label LblBombaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   1995
               TabIndex        =   6
               Top             =   1605
               Width           =   5895
            End
            Begin VB.Label LblBomba 
               AutoSize        =   -1  'True
               Caption         =   "&Bomba :"
               Height          =   210
               Left            =   405
               TabIndex        =   4
               Top             =   1605
               Width           =   585
            End
            Begin VB.Label LblEmpresaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   3945
               TabIndex        =   52
               Top             =   1200
               Width           =   3945
            End
            Begin VB.Label LblEmpresa 
               AutoSize        =   -1  'True
               Caption         =   "&Empresa :"
               Height          =   210
               Left            =   2505
               TabIndex        =   50
               Top             =   1200
               Width           =   720
            End
            Begin VB.Label LblCodigo 
               AutoSize        =   -1  'True
               Caption         =   "&Código :"
               Height          =   210
               Left            =   405
               TabIndex        =   37
               Top             =   1200
               Width           =   585
            End
            Begin VB.Image Image1 
               BorderStyle     =   1  'Fixed Single
               Height          =   1575
               Left            =   9000
               Picture         =   "FrmCombBico.frx":712A
               Stretch         =   -1  'True
               Top             =   300
               Width           =   1635
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               Caption         =   "&Tanque :"
               Height          =   210
               Left            =   405
               TabIndex        =   7
               Top             =   1995
               Width           =   630
            End
            Begin VB.Label LblTanqueDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   1995
               TabIndex        =   9
               Top             =   1995
               Width           =   5895
            End
            Begin VB.Label LblCombustivel 
               Alignment       =   2  'Center
               BackColor       =   &H00000080&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   345
               Left            =   405
               TabIndex        =   10
               Top             =   2415
               Width           =   7515
            End
         End
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   39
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
         TabIndex        =   40
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCombBico.frx":A260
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
         Picture         =   "FrmCombBico.frx":A9B2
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
         Picture         =   "FrmCombBico.frx":B104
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
         Picture         =   "FrmCombBico.frx":B856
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
         Picture         =   "FrmCombBico.frx":BFA8
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   315
         Left            =   5535
         TabIndex        =   46
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   7360
         TabIndex        =   47
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10650
         Top             =   5490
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
         Top             =   5340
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
               Picture         =   "FrmCombBico.frx":C542
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombBico.frx":C85E
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombBico.frx":CB7A
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombBico.frx":CE96
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombBico.frx":D772
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombBico.frx":DA8E
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombBico.frx":DEE2
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombBico.frx":E336
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombBico.frx":E652
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCombBico.frx":E96C
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   38
         ToolTipText     =   "Efetivar"
         Top             =   5070
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmCombBico.frx":F246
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
         Left            =   60
         TabIndex        =   49
         Top             =   4770
         Width           =   11265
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
            Object.ToolTipText     =   "Importar Todos os Bicos"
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
Attribute VB_Name = "FrmCombBico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblCombBico As Recordset
Dim TblCombBicoAux As Recordset
Dim Codigo As String
Dim TabelaCriada As String
'********************************************************************************************************************************
'************************************************* INTERVERCAO ******************************************************************
'********************************************************************************************************************************
Dim ColunaIntervercaoSel As String
Dim WithEvents TblGridCombBicoIntervencao As Recordset
Attribute TblGridCombBicoIntervencao.VB_VarHelpID = -1
'********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    Ativa_Botao
    '****************************************************************************************************************************
    '********************************************* INTERVERCAO ******************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "CombBicoIntervencaoTmp"
    IndiceTmp = "Empresa,Codigo,Data"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* INTERVERCAO ******************************************************************
    '****************************************************************************************************************************
    Set TblGridCombBicoIntervencao = New Recordset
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
    TxtBomba.Enabled = True
    TxtTanque.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtEmpresa.Enabled = False
    TxtBomba.Enabled = False
    TxtTanque.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblCombBico.EOF Or TblCombBico.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM CombBico WHERE Codigo = " + MSqlStr(TblCombBico("Codigo"))
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCombBicoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCombBicoAux("Codigo"))) Then TxtCodigo = Trim(TblCombBicoAux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblCombBicoAux("Empresa"))) Then TxtEmpresa = Trim(TblCombBicoAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblCombBicoAux("Bomba"))) Then TxtBomba = Trim(TblCombBicoAux("Bomba")) Else TxtBomba = ""
    If Not (IsNull(TblCombBicoAux("Tanque"))) Then TxtTanque = Trim(TblCombBicoAux("Tanque")) Else TxtTanque = ""
    DescricaoEmpresa
    DescricaoBomba
    DescricaoTanque
    Codigo = TxtCodigo
    DispLblNavegacao
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DisplayIntervercao
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtCodigo Then Exit Sub
    TabelaCriada = TxtCodigo
    '****************************************************************************************************************************
    '********************************************* INTERVERCAO ******************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE CombBicoIntervencaoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO CombBicoIntervencaoTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  CombBicoIntervencao " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TxtEmpresa)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraIntervercaoDados.Enabled = True
    Else
        FraIntervercaoDados.Enabled = False
    End If
End Sub
Private Sub DispLblNavegacao()
    If TxtCodigo <> "" Then
        If LblCombustivel <> "" Then
           Combustivel = Left(LblCombustivel, InStr(LblCombustivel, "Vista:") - 1)
        Else
           Combustivel = ""
        End If
        LblNavegacao = "BICO : " + TxtCodigo + "-" + Combustivel + " " + LblBombaDescricao + "   " + LblTanqueDescricao
        LblNavegacao.Visible = True
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtCodigo = "" Then Exit Sub
    For A = 0 To 10
        TxtGridIntervercao(A) = ""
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Bomba": CpoTxt(NCpo) = TxtBomba: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tanque": CpoTxt(NCpo) = TxtTanque: CpoMas(NCpo) = "##"
    '****************************************************************************************************************************
    '********************************************* INTERVERCAO ******************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE CombBicoIntervencao WHERE Codigo = " + MSqlStr(TxtCodigo)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE CombBico WHERE Codigo = " + MSqlStr(TxtCodigo)
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO CombBico(" + Chr(13)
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
        '********************************************* INTERVERCAO ******************************************************************
        '****************************************************************************************************************************
        SQL = "INSERT INTO CombBicoIntervencao "
        SQL = SQL + " SELECT * FROM CombBicoIntervencaoTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CombBico SET " + Chr(13)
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
        '********************************************* INTERVERCAO ******************************************************************
        '****************************************************************************************************************************
        SQL = "INSERT INTO CombBicoIntervencao "
        SQL = SQL + " SELECT * FROM CombBicoIntervencaoTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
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
    TxtBomba = ""
    TxtTanque = ""
    LblEmpresaDescricao.Caption = ""
    LblBombaDescricao.Caption = ""
    LblTanqueDescricao.Caption = ""
    LblCombustivel.Caption = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
    '****************************************************************************************************************************
    '********************************************* INTERVERCAO ******************************************************************
    '****************************************************************************************************************************
    ScrollIntervercao = 0
    For A = 0 To 10
        TxtGridIntervercao(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE CombBicoIntervencaoTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCombBicoIntervencao.Close
    On Error GoTo 0
    SQL = "SELECT 1 FROM DUAL"
    TblGridCombBicoIntervencao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridIntervercao.DataSource = TblGridCombBicoIntervencao
    '****************************************************************************************************************************
End Sub
Private Sub PosicionarGrid()
    '****************************************************************************************************************************
    '********************************************* INTERVERCAO ******************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollIntervercao.Min = 0
    ScrollIntervercao.Value = 0
    ScrollIntervercao.Max = 0
    For A = 0 To 10
        TxtGridIntervercao(A).Alignment = DBGridIntervercao.Columns(A).Alignment
        TxtGridIntervercao(A).Top = 0
        TxtGridIntervercao(A).Left = PosL
        TxtGridIntervercao(A).Width = DBGridIntervercao.Columns(A).Width
        ScrollIntervercao.Max = ScrollIntervercao.Max + DBGridIntervercao.Columns(A).Width
        PosL = PosL + DBGridIntervercao.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraIntervercaoPrincipal.Caption = ""
    FraIntervercao.Caption = ""
    FraIntervercaoBase.Caption = ""
    FraIntervercaoNavega.Caption = ""
    FraIntervercaoDados.Caption = ""
    FraIntervercaoBase.BorderStyle = 0
    FraIntervercaoNavega.BorderStyle = 0
    FraIntervercaoDados.BorderStyle = 0
    FraIntervercaoBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridIntervercao.Left = 100
    DBGridIntervercao.Top = 50
    DBGridIntervercao.Height = 1500
    DBGridIntervercao.Width = PosL
    '****************************************************************************************************************************
    FraIntervercao.Left = 100
    FraIntervercao.Top = 150
    FraIntervercao.Height = 2800
    FraIntervercao.Width = 10300
    '****************************************************************************************************************************
    FraIntervercaoBase.Left = 700
    FraIntervercaoBase.Top = 120
    FraIntervercaoBase.Height = 2100
    FraIntervercaoBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraIntervercaoNavega.Left = 0
    FraIntervercaoNavega.Top = 0
    FraIntervercaoNavega.Height = 1550
    FraIntervercaoNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraIntervercaoDados.Left = 0
    FraIntervercaoDados.Top = 1600
    FraIntervercaoDados.Height = 500
    FraIntervercaoDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraIntervercaoBotao.Left = 1000
    FraIntervercaoBotao.Top = 2300
    FraIntervercaoBotao.Height = 400
    FraIntervercaoBotao.Width = 1300
    '****************************************************************************************************************************
    CmdIntervercaoFirst.Left = 100
    CmdIntervercaoFirst.Top = 500
    CmdIntervercaoFirst.Height = 300
    CmdIntervercaoFirst.Width = 300
    '****************************************************************************************************************************
    CmdIntervercaoPrevious.Left = 100
    CmdIntervercaoPrevious.Top = 800
    CmdIntervercaoPrevious.Height = 300
    CmdIntervercaoPrevious.Width = 300
    '****************************************************************************************************************************
    CmdIntervercaoNext.Left = 100
    CmdIntervercaoNext.Top = 1100
    CmdIntervercaoNext.Height = 300
    CmdIntervercaoNext.Width = 300
    '****************************************************************************************************************************
    CmdIntervercaoLast.Left = 100
    CmdIntervercaoLast.Top = 1400
    CmdIntervercaoLast.Height = 300
    CmdIntervercaoLast.Width = 300
    '****************************************************************************************************************************
    CmdIntervercaoScroll.Left = 500
    '****************************************************************************************************************************
End Sub
Private Sub ScrollIntervercao_Change()
    '****************************************************************************************************************************
    '********************************************* INTERVERCAO ******************************************************************
    '****************************************************************************************************************************
    FraIntervercaoNavega.Left = -ScrollIntervercao.Value
    FraIntervercaoDados.Left = -ScrollIntervercao.Value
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
        FraIntervercaoDados.Enabled = True
    Else
        FraIntervercaoDados.Enabled = False
    End If
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 1 Then
        If Opcao = "I" Or Opcao = "A" Then
            CmdIntervercao_Click (0)
        Else
            CmdIntervercao(0).SetFocus
        End If
    End If
End Sub
Private Sub Botao_Gravar()
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0

        '************************************************************************************************************************
        'If TxtCodigo  = "" Then TxtCodigo.SetFocus : Exit Sub
        'If TxtEmpresa  = "" Then TxtEmpresa.SetFocus : Exit Sub
        'If TxtBomba  = "" Then TxtBomba.SetFocus : Exit Sub
        'If TxtTanque  = "" Then TxtTanque.SetFocus : Exit Sub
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
        FrmGridCombBico.Show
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
    Rpt = "CombBico.Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("CombBico.rpt") Then Sql_CombBico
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
Private Sub Sql_CombBico()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     CombBico.Codigo," + Chr(13)
    SQL = SQL + "     CombBico.Bomba," + Chr(13)
    SQL = SQL + "     CombBico.Tanque," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     T" + UsuarioCodigo + "_WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CombBomba.Empresa," + Chr(13)
    SQL = SQL + "     CombBomba.Nome," + Chr(13)
    SQL = SQL + "     CombTanque.Nome" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".CombBico CombBico," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CombBomba CombBomba," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CombTanque CombTanque" + Chr(13)
    SQL = SQL + " WHERE CombBico.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CombBico.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   CombBico.Bomba = CombBomba.Codigo" + Chr(13)
    SQL = SQL + " AND   CombBico.Tanque = CombTanque.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "      CombBico.Codigo ASC" + Chr(13)
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Codigo <> TxtCodigo Then
            SQL = "SELECT Codigo FROM CadCombBico WHERE Codigo = " + MSqlStr(TxtCodigo)
            SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
            Set TblCombBico = AbreTabela.SqlSELECT(SQL)
            If Not (TblCombBico.EOF) Then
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
    TblCombBico.MoveFirst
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
    If TblCombBico.BOF Then Exit Sub
    TblCombBico.MovePrevious
    If TblCombBico.BOF Then Exit Sub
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
    If TblCombBico.EOF Then Exit Sub
    TblCombBico.MoveNext
    If TblCombBico.EOF Then Exit Sub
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
    TblCombBico.MoveLast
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
    Navega.SelStart = TblCombBico.AbsolutePosition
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
    TblCombBico.MoveFirst
    TblCombBico.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM CombBico"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM CombBico"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Codigo"
    Set TblCombBico = AbreTabela.SqlSELECT(SQL)
    TblCombBico.MoveFirst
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
    SQL = "SELECT Count(*) FROM CombBico"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM CombBico"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblCombBico = AbreTabela.SqlSELECT(SQL)
    TblCombBico.MoveFirst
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
            TxtCodigo = MFormat(MVal(PSqlMaxReg("CombBico", "Codigo")) + 1, "##")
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
        FrmGridCombBico.Show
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
    SQL = "SELECT Codigo FROM CombBico WHERE Codigo = " + MSqlStr(TxtCodigo)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCombBico = AbreTabela.SqlSELECT(SQL)
    If Not (TblCombBico.EOF) Then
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
Private Sub TxtBomba_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtBomba.SelStart = 0
    TxtBomba.SelLength = Len(TxtBomba)
    TxtBomba.BackColor = &H80000016
End Sub
Private Sub TxtBomba_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtBomba = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtBomba
        FrmGridCombBomba.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBomba_KeyPress(KeyAscii As Integer)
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
Private Sub TxtBomba_LostFocus()
    TxtBomba.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtBomba) <> 0 Then
        TxtBomba = MFormat(TxtBomba, "##")
        DescricaoBomba
        DispLblNavegacao
    End If
End Sub
Private Sub DescricaoBomba()
    If TxtBomba = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CombBomba WHERE Codigo = " + MSqlStr(TxtBomba)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblBombaDescricao.Caption = TblCons("Nome")
    Else
        LblBombaDescricao.Caption = ""
        If TxtBomba <> "" Then
            MsgBox "Bomba Não Cadastrado", vbExclamation, "Atenção"
            TxtBomba = ""
            TxtBomba.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTanque_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTanque.SelStart = 0
    TxtTanque.SelLength = Len(TxtTanque)
    TxtTanque.BackColor = &H80000016
End Sub
Private Sub TxtTanque_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTanque = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtTanque
        FrmGridCombTanque.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTanque_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Botao_Gravar
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTanque_LostFocus()
    TxtTanque.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTanque) <> 0 Then
        TxtTanque = MFormat(TxtTanque, "##")
        DescricaoTanque
    End If
End Sub
Private Sub DescricaoTanque()
    If TxtTanque = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CombTanque WHERE Codigo = " + MSqlStr(TxtTanque)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTanqueDescricao.Caption = TblCons("Nome")
        SQL = "SELECT * FROM CombCombustivel WHERE Codigo = " + MSqlStr(TblCons("Combustivel"))
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblConsComb = AbreTabela.SqlSELECT(SQL)
        LblCombustivel.Caption = TblConsComb("Nome") + "    Vista:" + MFormat(TblConsComb("VendaVista"), "999.99#,###") + " Prazo:" + MFormat(TblConsComb("VendaPrazo"), "999.99#,###") + " Convênio:" + MFormat(TblConsComb("VendaConvenio"), "999.99#,###")
        Set TblConsComb = Nothing
    Else
        LblTanqueDescricao.Caption = ""
        LblCombustivel.Caption = ""
        If TxtTanque <> "" Then
            MsgBox "Tanque Não Cadastrado", vbExclamation, "Atenção"
            TxtTanque = ""
            TxtTanque.SetFocus
        End If
    End If
    Set TblCons = Nothing
    DispLblNavegacao
End Sub
'********************************************************************************************************************************
'************************************************* INTERVERCAO ******************************************************************
'********************************************************************************************************************************
Private Sub CmdIntervercao_GotFocus(Index As Integer)
    ScrollIntervercao.Value = 0
    FraIntervercaoNavega.Left = 0
End Sub
Private Sub CmdIntervercao_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdIntervercao_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdIntervercao(Index).SetFocus
End Sub
Private Sub CmdIntervercao_Click(Index As Integer)
    If TxtCodigo = "" Then Exit Sub
    If ColunaIntervercaoSel = "" Then ColunaIntervercaoSel = "Data"
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " CombBicoIntervencaoTmp.Data As " + DBGridIntervercao.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CombBicoIntervencaoTmp.Intervencao As " + DBGridIntervercao.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " CombBicoIntervencaoTmp.Motivo As " + DBGridIntervercao.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " CombBicoIntervencaoTmp.Interventor As " + DBGridIntervercao.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " CombBicoIntervencaoTmp.Cnpj As " + DBGridIntervercao.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " CombBicoIntervencaoTmp.Cpf As " + DBGridIntervercao.Columns(5).DataField + " , " + Chr(13)
        SQL = SQL + " CombBicoIntervencaoTmp.Final As " + DBGridIntervercao.Columns(6).DataField + " , " + Chr(13)
        SQL = SQL + " CombBicoIntervencaoTmp.Inicial As " + DBGridIntervercao.Columns(7).DataField + " , " + Chr(13)
        SQL = SQL + " CombBicoIntervencaoTmp.Diferenca AS " + DBGridIntervercao.Columns(8).DataField + " , " + Chr(13)
        SQL = SQL + " CombBicoIntervencaoTmp.Afericao As " + DBGridIntervercao.Columns(9).DataField + " , " + Chr(13)
        SQL = SQL + " CombBicoIntervencaoTmp.Vendas As " + DBGridIntervercao.Columns(10).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  CombBicoIntervencaoTmp" + Chr(13)
        '************************************************************************************************************************
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaIntervercaoSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaIntervercaoSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",CombBicoIntervencaoTmp.Data"
        Else
            SQL = SQL + " ORDER BY CombBicoIntervencaoTmp.Data"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridCombBicoIntervencao.Close
        On Error GoTo 0
        TblGridCombBicoIntervencao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridIntervercao.DataSource = TblGridCombBicoIntervencao
        If Not (TblGridCombBicoIntervencao.EOF) Then TblGridCombBicoIntervencao.MoveFirst
        '************************************************************************************************************************
        CmdIntervercaoDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridIntervercao(0) = "" Then
        TxtGridIntervercao(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para as Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção"
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtGridIntervercao(0) = "" Then TxtGridIntervercao(0).SetFocus: Exit Sub
   'If TxtGridIntervercao(1) = "" Then TxtGridIntervercao(1).SetFocus: Exit Sub
    If TxtGridIntervercao(2).Visible = True And TxtGridIntervercao(2) = "" Then TxtGridIntervercao(2).SetFocus: Exit Sub
    If TxtGridIntervercao(3).Visible = True And TxtGridIntervercao(3) = "" Then TxtGridIntervercao(3).SetFocus: Exit Sub
    If TxtGridIntervercao(4).Visible = True And TxtGridIntervercao(4) = "" Then TxtGridIntervercao(4).SetFocus: Exit Sub
    If TxtGridIntervercao(5).Visible = True And TxtGridIntervercao(5) = "" Then TxtGridIntervercao(5).SetFocus: Exit Sub
    If TxtGridIntervercao(6) = "" Then TxtGridIntervercao(6).SetFocus: Exit Sub
    If TxtGridIntervercao(7) = "" Then TxtGridIntervercao(7).SetFocus: Exit Sub
    If TxtGridIntervercao(8) = "" Then TxtGridIntervercao(8).SetFocus: Exit Sub
    If TxtGridIntervercao(9) = "" Then TxtGridIntervercao(9).SetFocus: Exit Sub
    If TxtGridIntervercao(10) = "" Then TxtGridIntervercao(10).SetFocus: Exit Sub
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE CombBicoIntervencaoTmp " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Data = " + MSqlDat(TxtGridIntervercao(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 1 Then
        '************************************************************************************************************************
        AjustarSaldo (CDate(TxtGridIntervercao(0)))
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If Index = 0 Then
        SQL = "INSERT INTO CombBicoIntervencaoTmp (" + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "Codigo" + ", " + Chr(13)
        SQL = SQL + "Data" + ", " + Chr(13)
        SQL = SQL + "Intervencao" + ", " + Chr(13)
        SQL = SQL + "Motivo" + ", " + Chr(13)
        SQL = SQL + "Interventor" + ", " + Chr(13)
        SQL = SQL + "Cnpj" + ", " + Chr(13)
        SQL = SQL + "Cpf" + ", " + Chr(13)
        SQL = SQL + "Final" + ", " + Chr(13)
        SQL = SQL + "Inicial" + ", " + Chr(13)
        SQL = SQL + "Diferenca" + ", " + Chr(13)
        SQL = SQL + "Afericao" + ", " + Chr(13)
        SQL = SQL + "Vendas" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
        SQL = SQL + MSqlDat(TxtGridIntervercao(0)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridIntervercao(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridIntervercao(2)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridIntervercao(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridIntervercao(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridIntervercao(5)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridIntervercao(6)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridIntervercao(7)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridIntervercao(8)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridIntervercao(9)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridIntervercao(10)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        AjustarSaldo (CDate(TxtGridIntervercao(0)))
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    DisplayIntervercao
    '****************************************************************************************************************************
    For A = 0 To 10
        TxtGridIntervercao(A) = ""
    Next A
    TxtGridIntervercao(0).SetFocus
End Sub
Private Sub DisplayIntervercao()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " CombBicoIntervencaoTmp.Data As " + DBGridIntervercao.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CombBicoIntervencaoTmp.Intervencao As " + DBGridIntervercao.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CombBicoIntervencaoTmp.Motivo As " + DBGridIntervercao.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CombBicoIntervencaoTmp.Interventor As " + DBGridIntervercao.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " CombBicoIntervencaoTmp.Cnpj As " + DBGridIntervercao.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " CombBicoIntervencaoTmp.Cpf As " + DBGridIntervercao.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " CombBicoIntervencaoTmp.Final As " + DBGridIntervercao.Columns(6).DataField + " , " + Chr(13)
    SQL = SQL + " CombBicoIntervencaoTmp.Inicial As " + DBGridIntervercao.Columns(7).DataField + " , " + Chr(13)
    SQL = SQL + " CombBicoIntervencaoTmp.Diferenca AS " + DBGridIntervercao.Columns(8).DataField + " , " + Chr(13)
    SQL = SQL + " CombBicoIntervencaoTmp.Afericao As " + DBGridIntervercao.Columns(9).DataField + " , " + Chr(13)
    SQL = SQL + " CombBicoIntervencaoTmp.Vendas As " + DBGridIntervercao.Columns(10).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  CombBicoIntervencaoTmp" + Chr(13)
    SQL = SQL + " ORDER BY CombBicoIntervencaoTmp.Data"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCombBicoIntervencao.Close
    On Error GoTo 0
    TblGridCombBicoIntervencao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridIntervercao.DataSource = TblGridCombBicoIntervencao
    If Not (TblGridCombBicoIntervencao.EOF) Then TblGridCombBicoIntervencao.MoveLast
    '****************************************************************************************************************************
    CmdIntervercaoScroll.Min = 1
    If TblGridCombBicoIntervencao.RecordCount > 2 Then
        CmdIntervercaoScroll.Max = TblGridCombBicoIntervencao.RecordCount
    Else
        CmdIntervercaoScroll.Max = 2
    End If
    CmdIntervercaoScroll.Value = CmdIntervercaoScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdIntervercaoFirst_Click()
    On Error Resume Next
    If Not (TblGridCombBicoIntervencao.EOF) Then TblGridCombBicoIntervencao.MoveFirst
    CmdIntervercaoFirst.SetFocus
    '****************************************************************************************************************************
    CmdIntervercaoScroll.Min = 1
    CmdIntervercaoScroll.Value = 1
    CmdIntervercaoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdIntervercaoPrevious_Click()
    On Error Resume Next
    If Not TblGridCombBicoIntervencao.BOF Then TblGridCombBicoIntervencao.MovePrevious
    If DBGridIntervercao.Row < 0 Then TblGridCombBicoIntervencao.MoveFirst
    CmdIntervercaoPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdIntervercaoScroll.Value > CmdIntervercaoScroll.Min Then CmdIntervercaoScroll.Value = CmdIntervercaoScroll.Value - 1
    CmdIntervercaoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdIntervercaoNext_Click()
    On Error Resume Next
    If Not TblGridCombBicoIntervencao.EOF Then TblGridCombBicoIntervencao.MoveNext
    If DBGridIntervercao.Row < 0 Then TblGridCombBicoIntervencao.MoveLast
    CmdIntervercaoNext.SetFocus
    '****************************************************************************************************************************
    If CmdIntervercaoScroll.Value < CmdIntervercaoScroll.Max Then CmdIntervercaoScroll.Value = CmdIntervercaoScroll.Value + 1
    CmdIntervercaoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdIntervercaoLast_Click()
    On Error Resume Next
    If Not (TblGridCombBicoIntervencao.EOF) Then TblGridCombBicoIntervencao.MoveLast
    CmdIntervercaoLast.SetFocus
    '****************************************************************************************************************************
    CmdIntervercaoScroll.Min = 1
    CmdIntervercaoScroll.Value = CmdIntervercaoScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdIntervercaoScroll_Scroll()
    On Error Resume Next
    If Not (TblGridCombBicoIntervencao.EOF) Then TblGridCombBicoIntervencao.MoveFirst
    For A = 1 To CmdIntervercaoScroll.Value - 1
        If Not TblGridCombBicoIntervencao.EOF Then TblGridCombBicoIntervencao.MoveNext
    Next A
    If DBGridIntervercao.Row < 0 Then TblGridCombBicoIntervencao.MoveLast
    CmdIntervercaoDisp
End Sub
Private Sub CmdIntervercaoDisp()
    On Error Resume Next
    ColunaIntervercaoSel = DBGridIntervercao.Columns(DBGridIntervercao.SelStartCol).DataField
    CmdIntervercao(2).ToolTipText = "Classificar por " + ColunaIntervercaoSel
    On Error Resume Next
    For A = 0 To 10
        TxtGridIntervercao(A) = DBGridIntervercao.Columns(A)
    Next A
End Sub
Private Sub DBGridIntervercao_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaIntervercaoSel = DBGridIntervercao.Columns(DBGridIntervercao.SelStartCol).DataField
    CmdIntervercao(2).ToolTipText = "Classificar por " + ColunaIntervercaoSel
    On Error Resume Next
    For A = 0 To 10
        TxtGridIntervercao(A) = DBGridIntervercao.Columns(A)
    Next A
    TxtGridIntervercao(0).SetFocus
End Sub
Private Sub TxtGridIntervercao_GotFocus(Index As Integer)
    '****************************************************************************************************************************
    If Index = 0 Then
         If (TxtGridIntervercao(Index) = "" Or Val(TxtGridIntervercao(Index)) = 0) Then
             TxtGridIntervercao(Index) = CStr(TblWorkEmp("Data"))
         End If
    End If
    '****************************************************************************************************************************
    If Index = 4 Then
       MensStatusBar "[F1]-Grid"
    End If
    '****************************************************************************************************************************
    TxtGridIntervercao(Index).SelStart = 0
    TxtGridIntervercao(Index).SelLength = Len(TxtGridIntervercao(Index))
    TxtGridIntervercao(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        If TxtGridIntervercao(A).Visible = True Then
           ScrollPosicao = ScrollPosicao + TxtGridIntervercao(A).Width
        End If
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollIntervercao.Value = ScrollPosicao
    FraIntervercaoNavega.Left = -ScrollIntervercao.Value
End Sub
Private Sub TxtGridIntervercao_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 4 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            Me.TxtGridIntervercao(Index) = ""
            FocoPoint = True
            FGrid = True
            Set Foco = Me.TxtGridIntervercao(Index)
            Transfer = "FOCO1"
            FrmGridCadFornecedor.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridIntervercao_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 2 Then TxtGridIntervercao(4).SetFocus: Exit Sub
        If Index = 0 And TxtGridIntervercao(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 9 Then
            CmdIntervercao(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 0 Then
        If KeyAscii = Asc("/") Then Exit Sub
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
    If Index = 4 Or Index = 5 Then
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
    If Index >= 6 Then
        If Index = 8 And KeyAscii = Asc("-") Then Exit Sub
        If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
        If KeyAscii = Asc(",") Then Exit Sub
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridIntervercao_LostFocus(Index As Integer)
    Dim Masc(10) As String
    Masc(0) = "##/##/####"              'Data
    Masc(1) = ""                        'Intervencao
    Masc(2) = ""                        'Motivo
    Masc(3) = ""                        'Interventor
    Masc(4) = "##############"          'Cnpj
    Masc(5) = "###########"             'Cpf
    Masc(6) = "999999#,###"             'Final
    Masc(7) = "999999#,###"             'Inicial
    Masc(8) = "999999#,###"             'Diferenca
    Masc(9) = "999999#,###"             'Afericao
    Masc(10) = "999999#,###"            'Vendas
    TxtGridIntervercao(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridIntervercao(0) = "" And FocoPoint = False Then
        For A = 0 To 10
            TxtGridIntervercao(A) = ""
        Next A
        Exit Sub
    End If
    If Index = 1 Then
       If MVal(TxtGridIntervercao(1)) = 0 Then
          DBGridIntervercao.Columns(2).Visible = False
          DBGridIntervercao.Columns(3).Visible = False
          DBGridIntervercao.Columns(4).Visible = False
          DBGridIntervercao.Columns(5).Visible = False
          TxtGridIntervercao(2).Visible = False
          TxtGridIntervercao(3).Visible = False
          TxtGridIntervercao(4).Visible = False
          TxtGridIntervercao(5).Visible = False
          TxtGridIntervercao(1) = ""
          TxtGridIntervercao(2) = ""
          TxtGridIntervercao(3) = ""
          TxtGridIntervercao(4) = ""
          TxtGridIntervercao(5) = ""
          TxtGridIntervercao(6).SetFocus
       Else
          DBGridIntervercao.Columns(2).Visible = True
          DBGridIntervercao.Columns(3).Visible = True
          DBGridIntervercao.Columns(4).Visible = True
          DBGridIntervercao.Columns(5).Visible = True
          TxtGridIntervercao(2).Visible = True
          TxtGridIntervercao(3).Visible = True
          TxtGridIntervercao(4).Visible = True
          TxtGridIntervercao(5).Visible = True
          TxtGridIntervercao(2).SetFocus
       End If
        '****************************************************************************************************************************
         PosL = 400
         ScrollIntervercao.Min = 0
         ScrollIntervercao.Value = 0
         ScrollIntervercao.Max = 0
         For A = 0 To 10
             If DBGridIntervercao.Columns(A).Visible = True Then
                TxtGridIntervercao(A).Alignment = DBGridIntervercao.Columns(A).Alignment
                TxtGridIntervercao(A).Top = 0
                TxtGridIntervercao(A).Left = PosL
                TxtGridIntervercao(A).Width = DBGridIntervercao.Columns(A).Width
                ScrollIntervercao.Max = ScrollIntervercao.Max + DBGridIntervercao.Columns(A).Width
                PosL = PosL + DBGridIntervercao.Columns(A).Width
             End If
         Next A
         ScrollIntervercao.Value = 0
        '****************************************************************************************************************************
        Exit Sub
        '****************************************************************************************************************************
    End If
    If Len(TxtGridIntervercao(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridIntervercao(Index): Mascara: TxtGridIntervercao(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " CombBicoIntervencaoTmp.Data As " + DBGridIntervercao.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CombBicoIntervencaoTmp.Intervencao As " + DBGridIntervercao.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CombBicoIntervencaoTmp.Motivo As " + DBGridIntervercao.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " CombBicoIntervencaoTmp.Interventor As " + DBGridIntervercao.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " CombBicoIntervencaoTmp.Cnpj As " + DBGridIntervercao.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " CombBicoIntervencaoTmp.Cpf As " + DBGridIntervercao.Columns(5).DataField + " , " + Chr(13)
            SQL = SQL + " CombBicoIntervencaoTmp.Final As " + DBGridIntervercao.Columns(6).DataField + " , " + Chr(13)
            SQL = SQL + " CombBicoIntervencaoTmp.Inicial As " + DBGridIntervercao.Columns(7).DataField + " , " + Chr(13)
            SQL = SQL + " CombBicoIntervencaoTmp.Diferenca AS " + DBGridIntervercao.Columns(8).DataField + " , " + Chr(13)
            SQL = SQL + " CombBicoIntervencaoTmp.Afericao As " + DBGridIntervercao.Columns(9).DataField + " , " + Chr(13)
            SQL = SQL + " CombBicoIntervencaoTmp.Vendas As " + DBGridIntervercao.Columns(10).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  CombBicoIntervencaoTmp" + Chr(13)
            SQL = SQL + " WHERE CombBicoIntervencaoTmp.Data = " + MSqlDat(TxtGridIntervercao(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 10
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridIntervercao(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridIntervercao(A): Mascara: TxtGridIntervercao(A) = MascRet
                        End If
                    Else
                        TxtGridIntervercao(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
        If Index = 4 Or Index = 5 Then
            GetCgcCpf = TxtGridIntervercao(Index)
            MsgInvCgcCpf = True
            ValidarCgcCpf
            If InvCgcCpf = True Then
                 TxtGridIntervercao(Index).SetFocus
                Exit Sub
            End If
        End If
        If Index = 4 Then
            SQL = "SELECT Nome FROM CadFornecedor WHERE CnpjCpf = " + MSqlStr(MFormat(TxtGridIntervercao(Index), "##.###.###/####-##"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
               TxtGridIntervercao(Index - 1) = TblCons("Nome")
            Else
                SQL = "SELECT Nome FROM CadFornecedor WHERE CnpjCpf = " + MSqlStr(MFormat(TxtGridIntervercao(Index), "###.###.###-##"))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                    TxtGridIntervercao(Index - 1) = TblCons("Nome")
                Else
                     MsgBox "Não Cadastrado", vbInformation, "Atenção"
                     Set TblCons = Nothing
                     TxtGridIntervercao(4).SetFocus
                End If
            End If
            Set TblCons = Nothing
        End If
        If Index = 6 Or Index = 7 Or Index = 8 Or Index = 9 Then
            If MVal(MVal(TxtGridIntervercao(6))) = 0 Then TxtGridIntervercao(6) = "0,000"
            If MVal(MVal(TxtGridIntervercao(7))) = 0 Then TxtGridIntervercao(7) = "0,000"
            If MVal(MVal(TxtGridIntervercao(8))) = 0 Then TxtGridIntervercao(8) = "0,000"
            If MVal(MVal(TxtGridIntervercao(9))) = 0 Then TxtGridIntervercao(9) = "0,000"
           'TxtGridIntervercao(10) = PFormat(MVal(TxtGridIntervercao(6)) - MVal(TxtGridIntervercao(7)) - MVal(TxtGridIntervercao(9)), "9999999#,###")
        End If
    End If
End Sub
'********************************************************************************************************************************
Private Sub ChkMovimento_Click()
    If ChkMovimento.Value = 0 Then
        For A = 1 To 5
            DBGridIntervercao.Columns(A).Visible = True
            TxtGridIntervercao(A).Visible = True
        Next A
        PosL = TxtGridIntervercao(0).Left
        For A = 0 To 10
            TxtGridIntervercao(A).Left = PosL
            PosL = PosL + TxtGridIntervercao(A).Width
        Next A
    Else
        For A = 1 To 5
            DBGridIntervercao.Columns(A).Visible = False
            TxtGridIntervercao(A).Visible = False
        Next A
        PosL = TxtGridIntervercao(0).Left
        PosL = PosL + TxtGridIntervercao(0).Width
        For A = 6 To 10
            TxtGridIntervercao(A).Left = PosL
            PosL = PosL + TxtGridIntervercao(A).Width
        Next A
    End If
End Sub
'********************************************************************************************************************************
Private Sub CmdBuscar_Click()
    '****************************************************************************************************************************
    For A = 0 To 10
        TxtGridIntervercao(A) = ""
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
        SQL = "SELECT Codigo FROM CombBico"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        SQL = SQL + " ORDER BY Empresa"
        Set TblCombBico = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Termometro2.Min = 0
        Termometro2.Value = 0
        Termometro2.Max = PSqlCount(SQL)
        Termometro2.Visible = True
        '************************************************************************************************************************
        If Not (TblCombBico.EOF) Then
            '********************************************************************************************************************
            TblCombBico.MoveFirst
            '********************************************************************************************************************
            While Not (TblCombBico.EOF)
                '****************************************************************************************************************
                Termometro2.Value = Termometro2.Value + 1
                '****************************************************************************************************************
                Opcao = "A"
                Gravar.Caption = "&Alterar"
                '****************************************************************************************************************
                Screen.MousePointer = vbHourglass
                '****************************************************************************************************************
                TxtCodigo = TblCombBico("Codigo")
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
                TblCombBico.MoveNext
                '****************************************************************************************************************
            Wend
            '********************************************************************************************************************
        End If
        '************************************************************************************************************************
        Set TblCombBico = Nothing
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
        Limpa_Campos
        Ativa_Botao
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
        Limpa_Campos
        Ativa_Botao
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
    If Index = 0 Then Importar: FraData.Visible = False: CmdIntervercao(0).SetFocus: Exit Sub
    If Index = 1 Then FraData.Visible = False: CmdIntervercao(0).SetFocus: Exit Sub
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub Importar()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_DataTmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL) + Chr(13)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE  " + "T" + UsuarioCodigo + "_DataTmp (" + Chr(13)
    SQL = SQL + " Data    DATE )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DataBase = TxtDatMin
    '****************************************************************************************************************************
    While Not (CDate(DataBase) > CDate(TxtDatMax))
        SQL = "INSERT INTO  " + "T" + UsuarioCodigo + "_DataTmp (Data) VALUES (" + MSqlDat(DataBase) + ")"
        AbreTabela.SqlSELECT (SQL)
        DataBase = CDate(DataBase) + 1
    Wend
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '********************************************* SELECIONANDO AJUSTE *********************************************************
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CombBicoIntervencaoAjusTmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL) + Chr(13)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".CombBicoIntervencaoAjusTmp AS" + Chr(13)
    SQL = SQL + " SELECT * FROM CombBicoIntervencaoTmp" + Chr(13)
    SQL = SQL + " WHERE  Data " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
    SQL = SQL + " AND    NVL(Diferenca, 0) <> 0" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE CombBicoIntervencaoTmp" + Chr(13)
    SQL = SQL + " WHERE  Data " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
    SQL = SQL + " AND   Intervencao IS NULL" + Chr(13)
    AbreTabela.SqlSELECT (SQL) + Chr(13)
    '****************************************************************************************************************************
    '********************************************* ANALISAR SAIDAS **************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT Data,SUM(Saidas) AS Saidas" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT  V.Data,SUM(I.Quantidade) AS Saidas" + Chr(13)
    SQL = SQL + "       FROM VendaEcf V," + Chr(13)
    SQL = SQL + "            VendaEcfCupomItem I" + Chr(13)
    SQL = SQL + "       WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + "       AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   V.Data " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
    SQL = SQL + "       AND   I.Produto IN (SELECT Codigo FROM CadProduto WHERE ANP IS NOT NULL)" + Chr(13)
    SQL = SQL + "       AND   I.Bico = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + "       GROUP BY V.Data" + Chr(13)
    SQL = SQL + "       UNION " + Chr(13)
    SQL = SQL + "       SELECT  Data,0 AS Saidas" + Chr(13)
    SQL = SQL + "       FROM " + "T" + UsuarioCodigo + "_DataTmp " + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " GROUP BY Data" + Chr(13)
    SQL = SQL + " ORDER BY Data" + Chr(13)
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
            Vendas = TblConsSai("Saidas")
            '********************************************************************************************************************
            SQL = "SELECT Data"
            SQL = SQL + " FROM CombBicoIntervencaoTmp" + Chr(13)
            SQL = SQL + " WHERE Data = " + MSqlDat(Data)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                SQL = "UPDATE CombBicoIntervencaoTmp SET " + Chr(13)
                SQL = SQL + " Vendas = " + MSqlNum(Saidas) + Chr(13)
                SQL = SQL + " WHERE Data = " + MSqlDat(Data) + Chr(13)
                SQL = SQL + " AND   Intervencao IS NULL" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = "INSERT INTO CombBicoIntervencaoTmp (" + Chr(13)
                SQL = SQL + "Empresa" + ", " + Chr(13)
                SQL = SQL + "Codigo" + ", " + Chr(13)
                SQL = SQL + "Data" + ", " + Chr(13)
                SQL = SQL + "Intervencao" + ", " + Chr(13)
                SQL = SQL + "Motivo" + ", " + Chr(13)
                SQL = SQL + "Interventor" + ", " + Chr(13)
                SQL = SQL + "Cnpj" + ", " + Chr(13)
                SQL = SQL + "Cpf" + ", " + Chr(13)
                SQL = SQL + "Final" + ", " + Chr(13)
                SQL = SQL + "Inicial" + ", " + Chr(13)
                SQL = SQL + "Afericao" + ", " + Chr(13)
                SQL = SQL + "Vendas" + ") " + Chr(13)
                SQL = SQL + " VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
                SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
                SQL = SQL + MSqlDat(Data) + ", " + Chr(13)
                SQL = SQL + MSqlStr("") + ", " + Chr(13)
                SQL = SQL + MSqlStr("") + ", " + Chr(13)
                SQL = SQL + MSqlStr("") + ", " + Chr(13)
                SQL = SQL + MSqlStr("") + ", " + Chr(13)
                SQL = SQL + MSqlStr("") + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                SQL = SQL + MSqlNum(Vendas) + ") " + Chr(13)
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
    SQL = SQL + " FROM  " + UsuarioOracle + ".CombBicoIntervencaoAjusTmp"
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
            SQL = "UPDATE CombBicoIntervencaoTmp SET" + Chr(13)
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
    '********************************************* GRAVANDO *********************************************************************
    '****************************************************************************************************************************
   'Gravar_Tabela
    '****************************************************************************************************************************
    '********************************************* DISPLAY **********************************************************************
    '****************************************************************************************************************************
    DisplayIntervercao
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub AjustarSaldo(Data As Date)
    Dim Inicial As Double
    Dim Final As Double
    Dim Diferenca  As Double
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " Final" + Chr(13)
    SQL = SQL + " FROM  CombBicoIntervencaoTmp" + Chr(13)
    SQL = SQL + " WHERE Data IN(" + Chr(13)
    SQL = SQL + "               SELECT MAX(Data) " + Chr(13)
    SQL = SQL + "               FROM  CombBicoIntervencaoTmp" + Chr(13)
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
    SQL = " SELECT ROWID AS PosROWID,Data,Intervencao,Final,Diferenca,Afericao,Vendas FROM CombBicoIntervencaoTmp" + Chr(13)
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
            If TblConsAjus("Data") = "27/01/2023" Then
               kk = kk
            End If
            '********************************************************************************************************************
            Inicial = Final
            '********************************************************************************************************************
            Diferenca = MVal(TblConsAjus("Diferenca"))
            '********************************************************************************************************************
            Vendas = TblConsAjus("Vendas")
            '********************************************************************************************************************
            Intervencao = MNull(TblConsAjus("Intervencao"))
            '********************************************************************************************************************
            If Intervencao = "" Then
               Final = Inicial + Vendas - Diferenca
               Afericao = 0
            Else
               Final = TblConsAjus("Final")
               Afericao = TblConsAjus("Afericao")
            End If
            '********************************************************************************************************************
            SQL = " UPDATE CombBicoIntervencaoTmp SET" + Chr(13)
            SQL = SQL + " Inicial = " + MSqlNum(Inicial) + "," + Chr(13)
            SQL = SQL + " Diferenca = " + MSqlNum(Diferenca) + "," + Chr(13)
            SQL = SQL + " Final = " + MSqlNum(Final) + "," + Chr(13)
            SQL = SQL + " Afericao = " + MSqlNum(Afericao) + " " + Chr(13)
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

