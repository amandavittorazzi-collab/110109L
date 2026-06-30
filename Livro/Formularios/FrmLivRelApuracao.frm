VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUPROGRESS.OCX"
Begin VB.Form FrmLivRelApuracao 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Livros de Apuração de Icms"
   ClientHeight    =   10350
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   21030
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmLivRelApuracao.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   10350
   ScaleWidth      =   21030
   Begin Threed.SSFrame FraRelatorio 
      Height          =   3195
      Left            =   18660
      TabIndex        =   302
      ToolTipText     =   "Duplo click para trocar nomes"
      Top             =   6900
      Visible         =   0   'False
      Width           =   4305
      _Version        =   65536
      _ExtentX        =   7594
      _ExtentY        =   5636
      _StockProps     =   14
      ForeColor       =   128
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
      Font3D          =   1
      Begin VB.ListBox ListaRelatorio 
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
         Height          =   2010
         ItemData        =   "FrmLivRelApuracao.frx":000C
         Left            =   120
         List            =   "FrmLivRelApuracao.frx":000E
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   304
         Top             =   400
         Width           =   4080
      End
      Begin VB.CheckBox ChTodosRel 
         Caption         =   "Check1"
         Height          =   210
         Left            =   140
         TabIndex        =   303
         ToolTipText     =   "Marcar e Desmarcar Todos"
         Top             =   140
         Width           =   160
      End
      Begin Threed.SSCommand CmdCancelImp 
         Height          =   600
         Left            =   2640
         TabIndex        =   305
         ToolTipText     =   "Sair"
         Top             =   2520
         Width           =   1275
         _Version        =   65536
         _ExtentX        =   2249
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelApuracao.frx":0010
      End
      Begin Threed.SSCommand CmdImpRel 
         Height          =   600
         Left            =   360
         TabIndex        =   306
         ToolTipText     =   "Imprimir o Relatório"
         Top             =   2520
         Width           =   1275
         _Version        =   65536
         _ExtentX        =   2249
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelApuracao.frx":032A
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         BackColor       =   &H80000002&
         Caption         =   "OPÇÕES DE RELATÓRIOS"
         ForeColor       =   &H80000009&
         Height          =   255
         Left            =   120
         TabIndex        =   307
         Top             =   120
         Width           =   4080
      End
   End
   Begin Threed.SSFrame FraImprimir 
      Height          =   10395
      Left            =   0
      TabIndex        =   143
      Top             =   0
      Width           =   21015
      _Version        =   65536
      _ExtentX        =   37068
      _ExtentY        =   18336
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
      Begin VB.CommandButton CmdApuracaoSt 
         Caption         =   "Apuração ST"
         Height          =   795
         Left            =   1500
         Picture         =   "FrmLivRelApuracao.frx":0C04
         Style           =   1  'Graphical
         TabIndex        =   144
         ToolTipText     =   "Apuração de Substituição Tributaria"
         Top             =   5640
         Visible         =   0   'False
         Width           =   795
      End
      Begin VB.Frame FraE112 
         Height          =   6450
         Left            =   19440
         TabIndex        =   152
         Top             =   4020
         Visible         =   0   'False
         Width           =   11445
         Begin VB.TextBox TxtChaveDoc 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1900
            MaxLength       =   44
            TabIndex        =   179
            Top             =   3850
            Width           =   8550
         End
         Begin VB.TextBox TxtDocumento 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1900
            MaxLength       =   64
            TabIndex        =   156
            Top             =   1500
            Width           =   4350
         End
         Begin VB.TextBox TxtProcesso 
            Height          =   315
            Left            =   7380
            MaxLength       =   60
            TabIndex        =   158
            Top             =   1500
            Width           =   1800
         End
         Begin VB.TextBox TxtOrigem 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   10100
            MaxLength       =   1
            TabIndex        =   160
            ToolTipText     =   "0-Sefaz 1-Justiça Federal 2-Justiça Estadual 9-Outros"
            Top             =   1500
            Width           =   250
         End
         Begin VB.TextBox TxtDescricao 
            Height          =   630
            Left            =   1900
            MaxLength       =   512
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   162
            Top             =   1850
            Width           =   8500
         End
         Begin VB.TextBox TxtComplemento 
            Height          =   630
            Left            =   1900
            MaxLength       =   512
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   164
            Top             =   2500
            Width           =   8500
         End
         Begin VB.TextBox TxtParticipante 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1900
            MaxLength       =   7
            TabIndex        =   166
            Top             =   3150
            Width           =   840
         End
         Begin VB.TextBox TxtModelo 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1900
            MaxLength       =   3
            TabIndex        =   169
            Top             =   3500
            Width           =   580
         End
         Begin VB.TextBox TxtSerie 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3150
            MaxLength       =   4
            TabIndex        =   171
            Top             =   3500
            Width           =   600
         End
         Begin VB.TextBox TxtSubserie 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   4770
            MaxLength       =   3
            TabIndex        =   173
            Top             =   3500
            Width           =   520
         End
         Begin VB.TextBox TxtDocumentoFiscal 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   7110
            MaxLength       =   9
            TabIndex        =   175
            Top             =   3500
            Width           =   1080
         End
         Begin VB.TextBox TxtData 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   9210
            MaxLength       =   10
            TabIndex        =   177
            Top             =   3500
            Width           =   1200
         End
         Begin VB.TextBox TxtItem 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1900
            MaxLength       =   7
            TabIndex        =   181
            Top             =   4200
            Width           =   840
         End
         Begin VB.TextBox TxtValor 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   1900
            MaxLength       =   16
            TabIndex        =   184
            Top             =   4550
            Width           =   1920
         End
         Begin Threed.SSCommand CmdE112Cancel 
            Height          =   600
            Left            =   7440
            TabIndex        =   186
            ToolTipText     =   "Excluir e Sair"
            Top             =   5430
            Width           =   2250
            _Version        =   65536
            _ExtentX        =   3958
            _ExtentY        =   1058
            _StockProps     =   78
            Outline         =   0   'False
            Picture         =   "FrmLivRelApuracao.frx":0F0E
         End
         Begin Threed.SSCommand CmdE112Ok 
            Height          =   600
            Left            =   1410
            TabIndex        =   185
            ToolTipText     =   "Gravar"
            Top             =   5430
            Width           =   2250
            _Version        =   65536
            _ExtentX        =   3958
            _ExtentY        =   1058
            _StockProps     =   78
            Outline         =   0   'False
            Picture         =   "FrmLivRelApuracao.frx":1228
         End
         Begin VB.Label LblChaveDoc 
            AutoSize        =   -1  'True
            Caption         =   "&Chave Doc :"
            Height          =   210
            Left            =   250
            TabIndex        =   178
            Top             =   3850
            Width           =   885
         End
         Begin VB.Label LblDocumento 
            AutoSize        =   -1  'True
            Caption         =   "&Doc.Arrecadação :"
            Height          =   210
            Left            =   255
            TabIndex        =   155
            Top             =   1500
            Width           =   1380
         End
         Begin VB.Label LblProcesso 
            AutoSize        =   -1  'True
            Caption         =   "&Processo :"
            Height          =   210
            Left            =   6480
            TabIndex        =   157
            Top             =   1500
            Width           =   780
         End
         Begin VB.Label LblOrigem 
            AutoSize        =   -1  'True
            Caption         =   "&Origem :"
            Height          =   210
            Left            =   9300
            TabIndex        =   159
            Top             =   1500
            Width           =   600
         End
         Begin VB.Label LblDescricao 
            AutoSize        =   -1  'True
            Caption         =   "&Descrição :"
            Height          =   210
            Left            =   250
            TabIndex        =   161
            Top             =   1850
            Width           =   825
         End
         Begin VB.Label LblComplemento 
            AutoSize        =   -1  'True
            Caption         =   "&Complemento :"
            Height          =   210
            Left            =   250
            TabIndex        =   163
            Top             =   2500
            Width           =   1050
         End
         Begin VB.Label LblParticipante 
            AutoSize        =   -1  'True
            Caption         =   "&Participante :"
            Height          =   210
            Left            =   250
            TabIndex        =   165
            Top             =   3150
            Width           =   930
         End
         Begin VB.Label LblParticipanteDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   2745
            TabIndex        =   167
            Top             =   3150
            Width           =   7665
         End
         Begin VB.Label LblModelo 
            AutoSize        =   -1  'True
            Caption         =   "&Modelo :"
            Height          =   210
            Left            =   250
            TabIndex        =   168
            Top             =   3500
            Width           =   600
         End
         Begin VB.Label LblSerie 
            AutoSize        =   -1  'True
            Caption         =   "&Serie :"
            Height          =   210
            Left            =   2640
            TabIndex        =   170
            Top             =   3500
            Width           =   465
         End
         Begin VB.Label LblSubserie 
            AutoSize        =   -1  'True
            Caption         =   "&Subserie :"
            Height          =   210
            Left            =   3990
            TabIndex        =   172
            Top             =   3500
            Width           =   735
         End
         Begin VB.Label LblDocumentoFiscal 
            AutoSize        =   -1  'True
            Caption         =   "&Documento Fiscal :"
            Height          =   210
            Left            =   5640
            TabIndex        =   174
            Top             =   3500
            Width           =   1365
         End
         Begin VB.Label LblData 
            AutoSize        =   -1  'True
            Caption         =   "&Data :"
            Height          =   210
            Left            =   8670
            TabIndex        =   176
            Top             =   3500
            Width           =   420
         End
         Begin VB.Label LblItem 
            AutoSize        =   -1  'True
            Caption         =   "&Item :"
            Height          =   210
            Left            =   250
            TabIndex        =   180
            Top             =   4200
            Width           =   375
         End
         Begin VB.Label LblItemDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   2750
            TabIndex        =   182
            Top             =   4200
            Width           =   5895
         End
         Begin VB.Label LblValor 
            AutoSize        =   -1  'True
            Caption         =   "&Valor :"
            Height          =   210
            Left            =   250
            TabIndex        =   183
            Top             =   4550
            Width           =   480
         End
         Begin VB.Label LblE112 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   345
            Left            =   250
            TabIndex        =   154
            Top             =   990
            Width           =   11000
         End
         Begin VB.Label Label19 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "REGISTROS E112 e E113"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   3720
            TabIndex        =   153
            Top             =   360
            Width           =   3495
         End
      End
      Begin Threed.SSCommand CmdOk 
         Height          =   795
         Left            =   240
         TabIndex        =   328
         ToolTipText     =   "Resumo de Apuração "
         Top             =   7530
         Visible         =   0   'False
         Width           =   11385
         _Version        =   65536
         _ExtentX        =   20082
         _ExtentY        =   1402
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelApuracao.frx":1542
      End
      Begin Threed.SSCommand CmdResumo 
         Height          =   795
         Left            =   210
         TabIndex        =   151
         ToolTipText     =   "Resumo de Apuração "
         Top             =   6570
         Width           =   11385
         _Version        =   65536
         _ExtentX        =   20082
         _ExtentY        =   1402
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelApuracao.frx":185C
      End
      Begin VB.Frame Fra_E115 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   6435
         Left            =   19980
         TabIndex        =   364
         Top             =   900
         Width           =   11445
         Begin VB.Frame FraE115Principal 
            Caption         =   "FraE115Principal"
            Height          =   3105
            Left            =   480
            TabIndex        =   366
            Top             =   1920
            Width           =   10500
            Begin VB.Frame FraE115 
               Caption         =   "FraE115"
               Height          =   2800
               Left            =   100
               TabIndex        =   367
               Top             =   150
               Width           =   10300
               Begin VB.HScrollBar ScrollE115 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2700
                  Max             =   6010
                  SmallChange     =   600
                  TabIndex        =   372
                  Top             =   2340
                  Width           =   7400
               End
               Begin VB.Frame FraE115Botao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   368
                  Top             =   2300
                  Width           =   1300
                  Begin Threed.SSCommand CmdE115 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   369
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivRelApuracao.frx":1B76
                  End
                  Begin Threed.SSCommand CmdE115 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   370
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivRelApuracao.frx":1E90
                  End
                  Begin Threed.SSCommand CmdE115 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   371
                     ToolTipText     =   "Classificar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivRelApuracao.frx":1FEA
                  End
               End
               Begin VB.Frame FraE115Base 
                  Caption         =   "FraE115Base"
                  Height          =   2100
                  Left            =   680
                  TabIndex        =   373
                  Top             =   120
                  Width           =   9500
                  Begin VB.Frame FraE115Navega 
                     Caption         =   "FraE115Navega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   374
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridE115 
                        Bindings        =   "FrmLivRelApuracao.frx":2584
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   375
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
                           DataField       =   "Codigo"
                           Caption         =   "Código"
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
                           Caption         =   "Descrição"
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
                        BeginProperty Column03 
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
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   7994,835
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1200,189
                           EndProperty
                           BeginProperty Column03 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   7994,835
                           EndProperty
                        EndProperty
                     End
                  End
                  Begin VB.Frame FraE115Dados 
                     Caption         =   "                                                                                           FraE115Dados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   376
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridE115 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   1215
                        TabIndex        =   380
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridE115 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   930
                        TabIndex        =   379
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridE115 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   645
                        Locked          =   -1  'True
                        TabIndex        =   378
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridE115 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        MaxLength       =   8
                        TabIndex        =   377
                        Top             =   0
                        Width           =   280
                     End
                  End
               End
               Begin VB.CommandButton CmdE115First 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivRelApuracao.frx":259C
                  Style           =   1  'Graphical
                  TabIndex        =   381
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdE115Previous 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivRelApuracao.frx":2E66
                  Style           =   1  'Graphical
                  TabIndex        =   382
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdE115Next 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivRelApuracao.frx":3730
                  Style           =   1  'Graphical
                  TabIndex        =   383
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdE115Last 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivRelApuracao.frx":3FFA
                  Style           =   1  'Graphical
                  TabIndex        =   384
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin MSComctlLib.Slider CmdE115Scroll 
                  Height          =   1335
                  Left            =   450
                  TabIndex        =   385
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
         Begin Threed.SSCommand CmdSpedE115_Sair 
            Height          =   795
            Left            =   450
            TabIndex        =   386
            ToolTipText     =   "Sair"
            Top             =   5250
            Width           =   10485
            _Version        =   65536
            _ExtentX        =   18494
            _ExtentY        =   1402
            _StockProps     =   78
            Outline         =   0   'False
            Picture         =   "FrmLivRelApuracao.frx":48C4
         End
         Begin VB.Label LblMsnE115 
            Alignment       =   2  'Center
            Caption         =   "E-115     Informações Adicionais da Apuração - Valores Declaratórios"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   24
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800080&
            Height          =   1065
            Left            =   600
            TabIndex        =   365
            Top             =   510
            Width           =   10305
         End
      End
      Begin VB.Frame FraResumo 
         Height          =   6450
         Left            =   10000
         TabIndex        =   187
         Top             =   210
         Visible         =   0   'False
         Width           =   11450
         Begin VB.TextBox TxtIcmsStVenc 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   8160
            MaxLength       =   16
            TabIndex        =   235
            Top             =   4000
            Visible         =   0   'False
            Width           =   1140
         End
         Begin VB.TextBox TxtIcmsStReceita 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   9450
            MaxLength       =   8
            TabIndex        =   236
            Top             =   4000
            Visible         =   0   'False
            Width           =   1140
         End
         Begin VB.TextBox TxtIcmsStRecolher 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   5850
            MaxLength       =   16
            TabIndex        =   233
            Top             =   4000
            Width           =   1500
         End
         Begin VB.TextBox TxtIcmsStObrig 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   7400
            MaxLength       =   3
            TabIndex        =   234
            Top             =   4000
            Visible         =   0   'False
            Width           =   540
         End
         Begin VB.TextBox TxtOutrosDebitoAjuste 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1830
            MaxLength       =   16
            TabIndex        =   200
            Top             =   2310
            Width           =   1500
         End
         Begin VB.TextBox TxtIcmsObrig 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   7400
            MaxLength       =   3
            TabIndex        =   229
            Top             =   3520
            Visible         =   0   'False
            Width           =   540
         End
         Begin VB.TextBox TxtDebitoObrig 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   7400
            MaxLength       =   3
            TabIndex        =   222
            Top             =   3060
            Visible         =   0   'False
            Width           =   540
         End
         Begin VB.TextBox TxtCreditoAjuste 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1830
            MaxLength       =   16
            TabIndex        =   206
            Top             =   3720
            Width           =   1500
         End
         Begin VB.TextBox TxtDebitoEspecial 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   5850
            MaxLength       =   16
            TabIndex        =   220
            Top             =   3075
            Width           =   1500
         End
         Begin VB.TextBox TxtEmpMesAno 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1830
            Locked          =   -1  'True
            MaxLength       =   7
            TabIndex        =   190
            Top             =   720
            Width           =   840
         End
         Begin VB.TextBox TxtDebito 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1830
            MaxLength       =   16
            TabIndex        =   192
            Top             =   1035
            Width           =   1500
         End
         Begin VB.TextBox TxtDebitoDocFiscal 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1830
            MaxLength       =   16
            TabIndex        =   194
            Top             =   1365
            Width           =   1500
         End
         Begin VB.TextBox TxtDebitoAjuste 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1830
            MaxLength       =   16
            TabIndex        =   196
            Top             =   1680
            Width           =   1500
         End
         Begin VB.TextBox TxtCreditoEstorno 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1830
            MaxLength       =   16
            TabIndex        =   208
            Top             =   4035
            Width           =   1500
         End
         Begin VB.TextBox TxtCredito 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1830
            MaxLength       =   16
            TabIndex        =   202
            Top             =   3075
            Width           =   1500
         End
         Begin VB.TextBox TxtCreditoDocFiscal 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1830
            MaxLength       =   16
            TabIndex        =   204
            Top             =   3405
            Width           =   1500
         End
         Begin VB.TextBox TxtDebitoEstorno 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1830
            MaxLength       =   16
            TabIndex        =   198
            Top             =   1995
            Width           =   1500
         End
         Begin VB.TextBox TxtSaldoAnterior 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   5775
            MaxLength       =   16
            TabIndex        =   210
            Top             =   720
            Width           =   1500
         End
         Begin VB.TextBox TxtSdoDevedor 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   5775
            MaxLength       =   16
            TabIndex        =   212
            Top             =   1035
            Width           =   1500
         End
         Begin VB.TextBox TxtDeducoes 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   5775
            MaxLength       =   16
            TabIndex        =   214
            Top             =   1365
            Width           =   1500
         End
         Begin VB.TextBox TxtIcmsRecolher 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   5850
            MaxLength       =   16
            TabIndex        =   228
            Top             =   3520
            Width           =   1500
         End
         Begin VB.TextBox TxtSdoCredor 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   5775
            MaxLength       =   16
            TabIndex        =   216
            Top             =   1680
            Width           =   1500
         End
         Begin VB.TextBox TxtValoresextra 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   5775
            MaxLength       =   16
            TabIndex        =   218
            Top             =   1995
            Width           =   1500
         End
         Begin VB.TextBox TxtIcmsReceita 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   9450
            MaxLength       =   8
            TabIndex        =   231
            Top             =   3520
            Visible         =   0   'False
            Width           =   1140
         End
         Begin VB.TextBox TxtDebitoReceita 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   9450
            MaxLength       =   16
            TabIndex        =   226
            Top             =   3060
            Visible         =   0   'False
            Width           =   1140
         End
         Begin VB.TextBox TxtIcmsVenc 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   8160
            MaxLength       =   16
            TabIndex        =   230
            Top             =   3520
            Visible         =   0   'False
            Width           =   1140
         End
         Begin VB.TextBox TxtDebitoVenc 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   8160
            MaxLength       =   16
            TabIndex        =   224
            Top             =   3060
            Visible         =   0   'False
            Width           =   1140
         End
         Begin Threed.SSCommand CmdImportar 
            Height          =   300
            Left            =   2700
            TabIndex        =   188
            ToolTipText     =   "Carregar Informações do Mês de Referência"
            Top             =   720
            Visible         =   0   'False
            Width           =   990
            _Version        =   65536
            _ExtentX        =   1746
            _ExtentY        =   529
            _StockProps     =   78
            BevelWidth      =   1
            AutoSize        =   1
            Picture         =   "FrmLivRelApuracao.frx":4BDE
         End
         Begin Threed.SSCommand CmdRetornar 
            Height          =   900
            Left            =   150
            TabIndex        =   238
            ToolTipText     =   "Retornar"
            Top             =   4400
            Visible         =   0   'False
            Width           =   11205
            _Version        =   65536
            _ExtentX        =   19764
            _ExtentY        =   1587
            _StockProps     =   78
            Outline         =   0   'False
            Picture         =   "FrmLivRelApuracao.frx":5178
         End
         Begin Threed.SSCommand CmdGravar 
            Height          =   1000
            Left            =   150
            TabIndex        =   237
            ToolTipText     =   "Gravar"
            Top             =   5310
            Width           =   11235
            _Version        =   65536
            _ExtentX        =   19817
            _ExtentY        =   1773
            _StockProps     =   78
            Outline         =   0   'False
            Picture         =   "FrmLivRelApuracao.frx":5492
         End
         Begin VB.Label LblIcmsStrecolher 
            AutoSize        =   -1  'True
            Caption         =   "&Icms St Recolher :"
            Height          =   210
            Left            =   4470
            TabIndex        =   232
            Top             =   4000
            Width           =   1305
         End
         Begin VB.Label LblOutrosDebitoAjuste 
            AutoSize        =   -1  'True
            Caption         =   "&Aj.Outros Debitos :"
            Height          =   210
            Left            =   375
            TabIndex        =   199
            Top             =   2310
            Width           =   1365
         End
         Begin VB.Label LblReceita 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Cod. Receita "
            Height          =   210
            Left            =   9480
            TabIndex        =   225
            Top             =   2760
            Visible         =   0   'False
            Width           =   960
         End
         Begin VB.Label LblObrig 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Obrig"
            Height          =   210
            Left            =   7485
            TabIndex        =   221
            Top             =   2760
            Visible         =   0   'False
            Width           =   405
         End
         Begin VB.Label LblVencimento 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Vencimento"
            Height          =   285
            Left            =   8160
            TabIndex        =   223
            Top             =   2760
            Visible         =   0   'False
            Width           =   1140
         End
         Begin VB.Label LblCreditoAjuste 
            AutoSize        =   -1  'True
            Caption         =   "&Credito Ajuste :"
            Height          =   210
            Left            =   360
            TabIndex        =   205
            Top             =   3720
            Width           =   1110
         End
         Begin VB.Label LblDebitoEspecial 
            AutoSize        =   -1  'True
            Caption         =   "&Debito Especial :"
            Height          =   210
            Left            =   4455
            TabIndex        =   219
            Top             =   3075
            Width           =   1185
         End
         Begin VB.Label LblEmpmesano 
            AutoSize        =   -1  'True
            Caption         =   "&Empresa-Mes Ano :"
            Height          =   210
            Left            =   375
            TabIndex        =   189
            Top             =   750
            Width           =   1425
         End
         Begin VB.Label LblDebito 
            AutoSize        =   -1  'True
            Caption         =   "&Debito :"
            Height          =   210
            Left            =   375
            TabIndex        =   191
            Top             =   1035
            Width           =   540
         End
         Begin VB.Label LblDebitodocfiscal 
            AutoSize        =   -1  'True
            Caption         =   "&Debito Doc Fiscal :"
            Height          =   210
            Left            =   375
            TabIndex        =   193
            Top             =   1365
            Width           =   1335
         End
         Begin VB.Label LblDebitoajuste 
            AutoSize        =   -1  'True
            Caption         =   "&Debito Ajuste :"
            Height          =   210
            Left            =   375
            TabIndex        =   195
            Top             =   1680
            Width           =   1050
         End
         Begin VB.Label LblCreditoestorno 
            AutoSize        =   -1  'True
            Caption         =   "&Credito Estorno :"
            Height          =   210
            Left            =   360
            TabIndex        =   207
            Top             =   4035
            Width           =   1200
         End
         Begin VB.Label LblCredito 
            AutoSize        =   -1  'True
            Caption         =   "&Credito :"
            Height          =   210
            Left            =   360
            TabIndex        =   201
            Top             =   3075
            Width           =   600
         End
         Begin VB.Label LblCreditodocfiscal 
            AutoSize        =   -1  'True
            Caption         =   "&Credito Doc Fiscal :"
            Height          =   210
            Left            =   360
            TabIndex        =   203
            Top             =   3405
            Width           =   1395
         End
         Begin VB.Label LblDebitoestorno 
            AutoSize        =   -1  'True
            Caption         =   "&Debito Estorno :"
            Height          =   210
            Left            =   375
            TabIndex        =   197
            Top             =   1995
            Width           =   1140
         End
         Begin VB.Label LblSaldoanterior 
            AutoSize        =   -1  'True
            Caption         =   "&Saldo Anterior :"
            Height          =   210
            Left            =   4455
            TabIndex        =   209
            Top             =   720
            Width           =   1125
         End
         Begin VB.Label LblSaldodevedor 
            AutoSize        =   -1  'True
            Caption         =   "&Saldo Devedor :"
            Height          =   210
            Left            =   4455
            TabIndex        =   211
            Top             =   1035
            Width           =   1155
         End
         Begin VB.Label LblDeducoes 
            AutoSize        =   -1  'True
            Caption         =   "&Deducoes :"
            Height          =   210
            Left            =   4455
            TabIndex        =   213
            Top             =   1365
            Width           =   825
         End
         Begin VB.Label LblIcmsrecolher 
            AutoSize        =   -1  'True
            Caption         =   "&Icms Recolher :"
            Height          =   210
            Left            =   4455
            TabIndex        =   227
            Top             =   3520
            Width           =   1110
         End
         Begin VB.Label LblSaldocredor 
            AutoSize        =   -1  'True
            Caption         =   "&Saldo Credor :"
            Height          =   210
            Left            =   4455
            TabIndex        =   215
            Top             =   1680
            Width           =   1035
         End
         Begin VB.Label LblValoresextra 
            AutoSize        =   -1  'True
            Caption         =   "&Valores Extra :"
            Height          =   210
            Left            =   4455
            TabIndex        =   217
            Top             =   1995
            Width           =   1080
         End
      End
      Begin VB.Frame FraSped 
         Height          =   6495
         Left            =   9700
         TabIndex        =   239
         Top             =   3780
         Visible         =   0   'False
         Width           =   11445
         Begin VB.Frame FraItemPrincipal 
            Caption         =   "FraItemPrincipal"
            Height          =   3105
            Left            =   480
            TabIndex        =   254
            Top             =   2310
            Width           =   10500
            Begin VB.Frame FraItem 
               Caption         =   "FraItem"
               Height          =   2800
               Left            =   100
               TabIndex        =   255
               Top             =   150
               Width           =   10300
               Begin VB.CommandButton CmdItemLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivRelApuracao.frx":5D6C
                  Style           =   1  'Graphical
                  TabIndex        =   282
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivRelApuracao.frx":6636
                  Style           =   1  'Graphical
                  TabIndex        =   281
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivRelApuracao.frx":6F00
                  Style           =   1  'Graphical
                  TabIndex        =   280
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivRelApuracao.frx":77CA
                  Style           =   1  'Graphical
                  TabIndex        =   279
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.Frame FraItemBase 
                  Caption         =   "FraItemBase"
                  Height          =   2100
                  Left            =   680
                  TabIndex        =   269
                  Top             =   120
                  Width           =   9500
                  Begin VB.Frame FraItemDados 
                     Caption         =   "                                                                                           FraItemDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   272
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   5
                        Left            =   1830
                        TabIndex        =   278
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        TabIndex        =   273
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   645
                        MaxLength       =   10
                        TabIndex        =   274
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   930
                        TabIndex        =   275
                        ToolTipText     =   "1/2/3/4/5/6 ou I"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   1215
                        TabIndex        =   276
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   4
                        Left            =   1500
                        TabIndex        =   277
                        Top             =   0
                        Width           =   280
                     End
                  End
                  Begin VB.Frame FraItemNavega 
                     Caption         =   "FraItemNavega"
                     Height          =   1250
                     Left            =   120
                     TabIndex        =   270
                     Top             =   240
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridItem 
                        Bindings        =   "FrmLivRelApuracao.frx":8094
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   271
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
                        ColumnCount     =   6
                        BeginProperty Column00 
                           DataField       =   "Sequencia"
                           Caption         =   "Sequência"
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
                           DataField       =   "Codigo"
                           Caption         =   "Código"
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
                        BeginProperty Column05 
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
                              ColumnWidth     =   884,976
                           EndProperty
                           BeginProperty Column01 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column02 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   4995,213
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   255,118
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1200,189
                           EndProperty
                           BeginProperty Column05 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   4995,213
                           EndProperty
                        EndProperty
                     End
                  End
               End
               Begin VB.Frame FraItemBotao 
                  Height          =   400
                  Left            =   690
                  TabIndex        =   256
                  Top             =   2310
                  Width           =   3615
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   257
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivRelApuracao.frx":80AC
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   258
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivRelApuracao.frx":83C6
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   259
                     ToolTipText     =   "Classificar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivRelApuracao.frx":8520
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   3
                     Left            =   900
                     TabIndex        =   260
                     ToolTipText     =   "Incluir/Alterar Registro E112-E113"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivRelApuracao.frx":8ABA
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   4
                     Left            =   1500
                     TabIndex        =   262
                     ToolTipText     =   "Buscar Lançamentos para a Geração de Dados de Observações Fiscais"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivRelApuracao.frx":9054
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   5
                     Left            =   1230
                     TabIndex        =   261
                     ToolTipText     =   "Buscar Lançamentos de Transf.Saldos entre Estabelecimentos-Cfop = 5602 e 5605"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     Caption         =   "5605"
                     BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                        Name            =   "Arial"
                        Size            =   6
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     BevelWidth      =   0
                     Picture         =   "FrmLivRelApuracao.frx":95EE
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   6
                     Left            =   1800
                     TabIndex        =   263
                     ToolTipText     =   "BuscarEstorno de Débito Gare/Gnre estado Goias"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     Caption         =   "GO"
                     ForeColor       =   32768
                     BevelWidth      =   0
                     Picture         =   "FrmLivRelApuracao.frx":9B88
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   7
                     Left            =   2100
                     TabIndex        =   264
                     ToolTipText     =   "Buscar Débitos Especiais FECOEP para o estado Rndonia"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     Caption         =   "RO"
                     ForeColor       =   32768
                     BevelWidth      =   0
                     Picture         =   "FrmLivRelApuracao.frx":9BA4
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   8
                     Left            =   2370
                     TabIndex        =   265
                     ToolTipText     =   "Buscar Estorno de Débito de Imobilizado e Uso e Consumo"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     Caption         =   "RO"
                     ForeColor       =   12583104
                     BevelWidth      =   0
                     Picture         =   "FrmLivRelApuracao.frx":9BC0
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   10
                     Left            =   2970
                     TabIndex        =   267
                     ToolTipText     =   "Buscar Energia Elétrica de Rondônia"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     Caption         =   "EE"
                     ForeColor       =   16512
                     BevelWidth      =   0
                     Picture         =   "FrmLivRelApuracao.frx":9BDC
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   11
                     Left            =   2690
                     TabIndex        =   266
                     ToolTipText     =   "Buscar Crédito de icms calculado pelo Ciap"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     Caption         =   "RO"
                     ForeColor       =   16711680
                     BevelWidth      =   0
                     Picture         =   "FrmLivRelApuracao.frx":9BF8
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   9
                     Left            =   0
                     TabIndex        =   389
                     ToolTipText     =   "Buscar Estorno de Débito de Imobilizado e Uso e Consumo"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     Caption         =   "RO"
                     ForeColor       =   12583104
                     BevelWidth      =   0
                     Picture         =   "FrmLivRelApuracao.frx":9C14
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   12
                     Left            =   3270
                     TabIndex        =   268
                     ToolTipText     =   "Buscar débito de Difal"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     Caption         =   "RS"
                     ForeColor       =   12583104
                     BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                        Name            =   "Arial"
                        Size            =   8.25
                        Charset         =   0
                        Weight          =   700
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     BevelWidth      =   0
                     Picture         =   "FrmLivRelApuracao.frx":9C30
                  End
               End
               Begin VB.HScrollBar ScrollItem 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   4455
                  Max             =   6010
                  SmallChange     =   600
                  TabIndex        =   287
                  Top             =   2340
                  Width           =   5640
               End
               Begin MSComctlLib.Slider CmdItemScroll 
                  Height          =   1335
                  Left            =   450
                  TabIndex        =   283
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
         Begin Threed.SSCommand CmdSpedCancel 
            Height          =   800
            Left            =   7590
            TabIndex        =   286
            ToolTipText     =   "Sair"
            Top             =   5610
            Width           =   3735
            _Version        =   65536
            _ExtentX        =   6588
            _ExtentY        =   1411
            _StockProps     =   78
            Outline         =   0   'False
            Picture         =   "FrmLivRelApuracao.frx":9C4C
         End
         Begin Threed.SSCommand CmdSpedRel 
            Height          =   800
            Left            =   3820
            TabIndex        =   285
            ToolTipText     =   "Gravar Valores e Gerar Relatório"
            Top             =   5610
            Width           =   3735
            _Version        =   65536
            _ExtentX        =   6588
            _ExtentY        =   1411
            _StockProps     =   78
            Outline         =   0   'False
            Picture         =   "FrmLivRelApuracao.frx":9F66
         End
         Begin Threed.SSCommand CmdSpedOk 
            Height          =   800
            Left            =   60
            TabIndex        =   284
            ToolTipText     =   "Gravar Valores e Transferir para a Primeira Coluna da Apuração"
            Top             =   5610
            Width           =   3735
            _Version        =   65536
            _ExtentX        =   6588
            _ExtentY        =   1411
            _StockProps     =   78
            Outline         =   0   'False
            Picture         =   "FrmLivRelApuracao.frx":A280
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00000000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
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
            Height          =   270
            Index           =   6
            Left            =   2850
            TabIndex        =   326
            Top             =   2040
            Width           =   1515
         End
         Begin VB.Label LblTotal 
            AutoSize        =   -1  'True
            Caption         =   "6-Deduções de Débitos :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   210
            Index           =   6
            Left            =   800
            TabIndex        =   325
            Top             =   2040
            Width           =   1995
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00000000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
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
            Height          =   270
            Index           =   16
            Left            =   4410
            TabIndex        =   324
            Top             =   2040
            Width           =   1515
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00000000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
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
            Height          =   270
            Index           =   26
            Left            =   5970
            TabIndex        =   323
            Top             =   2040
            Width           =   1515
         End
         Begin VB.Label Label26 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFC0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Total"
            Height          =   220
            Left            =   5970
            TabIndex        =   322
            Top             =   120
            Width           =   1515
         End
         Begin VB.Label Label25 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFC0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "C197"
            Height          =   220
            Left            =   4410
            TabIndex        =   321
            Top             =   120
            Width           =   1515
         End
         Begin VB.Label Label22 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFC0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Valores"
            Height          =   220
            Left            =   2850
            TabIndex        =   320
            Top             =   120
            Width           =   1515
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00004000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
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
            Height          =   270
            Index           =   25
            Left            =   5970
            TabIndex        =   319
            Top             =   1760
            Width           =   1515
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00008000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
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
            Height          =   270
            Index           =   27
            Left            =   5970
            TabIndex        =   318
            Top             =   1480
            Width           =   1515
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00008000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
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
            Height          =   270
            Index           =   23
            Left            =   5970
            TabIndex        =   317
            Top             =   1200
            Width           =   1515
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0000C000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   270
            Index           =   22
            Left            =   5970
            TabIndex        =   316
            Top             =   920
            Width           =   1515
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0000FF00&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   270
            Index           =   21
            Left            =   5970
            TabIndex        =   315
            Top             =   640
            Width           =   1515
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0080FF80&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Index           =   20
            Left            =   5970
            TabIndex        =   314
            Top             =   360
            Width           =   1515
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00004000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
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
            Height          =   270
            Index           =   15
            Left            =   4410
            TabIndex        =   313
            Top             =   1760
            Width           =   1515
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00008000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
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
            Height          =   270
            Index           =   17
            Left            =   4410
            TabIndex        =   312
            Top             =   1480
            Width           =   1515
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00008000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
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
            Height          =   270
            Index           =   13
            Left            =   4410
            TabIndex        =   311
            Top             =   1200
            Width           =   1515
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0000C000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   270
            Index           =   12
            Left            =   4410
            TabIndex        =   310
            Top             =   920
            Width           =   1515
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0000FF00&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   270
            Index           =   11
            Left            =   4410
            TabIndex        =   309
            Top             =   640
            Width           =   1515
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0080FF80&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Index           =   10
            Left            =   4410
            TabIndex        =   308
            Top             =   360
            Width           =   1515
         End
         Begin VB.Image Image3 
            BorderStyle     =   1  'Fixed Single
            Height          =   1650
            Left            =   8880
            Picture         =   "FrmLivRelApuracao.frx":AB5A
            Stretch         =   -1  'True
            Top             =   210
            Width           =   2355
         End
         Begin VB.Image Image2 
            Height          =   465
            Left            =   10410
            Picture         =   "FrmLivRelApuracao.frx":1451B
            Stretch         =   -1  'True
            Top             =   240
            Width           =   510
         End
         Begin VB.Label LblTotal 
            AutoSize        =   -1  'True
            Caption         =   "1-Outros Débitos :"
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
            Index           =   0
            Left            =   800
            TabIndex        =   240
            Top             =   360
            Width           =   1485
         End
         Begin VB.Label LblTotal 
            AutoSize        =   -1  'True
            Caption         =   "2-Estorno de Créditos :"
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
            Index           =   1
            Left            =   800
            TabIndex        =   242
            Top             =   640
            Width           =   1935
         End
         Begin VB.Label LblTotal 
            AutoSize        =   -1  'True
            Caption         =   "3-Outros Créditos :"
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
            Index           =   2
            Left            =   800
            TabIndex        =   244
            Top             =   920
            Width           =   1575
         End
         Begin VB.Label LblTotal 
            AutoSize        =   -1  'True
            Caption         =   "4-Estorno de Débitos :"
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
            Index           =   3
            Left            =   800
            TabIndex        =   246
            Top             =   1200
            Width           =   1815
         End
         Begin VB.Label LblTotal 
            AutoSize        =   -1  'True
            Caption         =   "I-Valor Informado:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00004000&
            Height          =   210
            Index           =   4
            Left            =   800
            TabIndex        =   250
            Top             =   1760
            Width           =   1485
         End
         Begin VB.Label LblTotal 
            Caption         =   "Total Informado para conferência :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000040&
            Height          =   375
            Index           =   5
            Left            =   8280
            TabIndex        =   252
            Top             =   1920
            Width           =   1395
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0080FF80&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Index           =   0
            Left            =   2850
            TabIndex        =   241
            Top             =   360
            Width           =   1515
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0000FF00&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   270
            Index           =   1
            Left            =   2850
            TabIndex        =   243
            Top             =   640
            Width           =   1515
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0000C000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   270
            Index           =   2
            Left            =   2850
            TabIndex        =   245
            Top             =   920
            Width           =   1515
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00008000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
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
            Height          =   270
            Index           =   3
            Left            =   2850
            TabIndex        =   247
            Top             =   1200
            Width           =   1515
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00004000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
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
            Height          =   270
            Index           =   5
            Left            =   2850
            TabIndex        =   251
            Top             =   1760
            Width           =   1515
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00000040&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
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
            Height          =   270
            Index           =   4
            Left            =   9720
            TabIndex        =   253
            Top             =   1920
            Width           =   1515
         End
         Begin VB.Label LblTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00008000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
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
            Height          =   270
            Index           =   7
            Left            =   2850
            TabIndex        =   249
            Top             =   1480
            Width           =   1515
         End
         Begin VB.Label LblTotal 
            AutoSize        =   -1  'True
            Caption         =   "5-Débitos Especiais :"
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
            Index           =   7
            Left            =   800
            TabIndex        =   248
            Top             =   1480
            Width           =   1695
         End
      End
      Begin VB.CommandButton CmdSped 
         Caption         =   "Códigos Sped"
         Height          =   795
         Left            =   140
         Picture         =   "FrmLivRelApuracao.frx":14825
         Style           =   1  'Graphical
         TabIndex        =   145
         ToolTipText     =   "Códigos de Apurações Físcais/Sped"
         Top             =   5650
         Width           =   1850
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "Sair"
         Height          =   795
         Left            =   9515
         Picture         =   "FrmLivRelApuracao.frx":14B2F
         Style           =   1  'Graphical
         TabIndex        =   150
         ToolTipText     =   "Sair"
         Top             =   5650
         Width           =   1850
      End
      Begin VB.CommandButton CmdP9 
         Height          =   795
         Left            =   7640
         Picture         =   "FrmLivRelApuracao.frx":14E39
         Style           =   1  'Graphical
         TabIndex        =   149
         ToolTipText     =   "Relatório de Apuração Modelo P9"
         Top             =   5650
         Width           =   1850
      End
      Begin VB.CommandButton CmdFiltrar 
         Caption         =   "Apuração"
         Height          =   795
         Left            =   3890
         Picture         =   "FrmLivRelApuracao.frx":15B83
         Style           =   1  'Graphical
         TabIndex        =   147
         ToolTipText     =   "Apuração -  Filtrar Dados - Buscando Valores"
         Top             =   5650
         Width           =   1850
      End
      Begin VB.CommandButton CmdImpOk 
         Caption         =   "Relatórios"
         Height          =   795
         Left            =   5770
         Picture         =   "FrmLivRelApuracao.frx":1644D
         Style           =   1  'Graphical
         TabIndex        =   148
         ToolTipText     =   "Gerar Relatórios"
         Top             =   5650
         Width           =   1850
      End
      Begin VB.CommandButton CmdSpedE115 
         Caption         =   "Informações Adicionais"
         Height          =   795
         Left            =   2015
         Picture         =   "FrmLivRelApuracao.frx":16D17
         Style           =   1  'Graphical
         TabIndex        =   146
         ToolTipText     =   "Informações Adicionais da Apuração - Valores Declaratórios"
         Top             =   5650
         Width           =   1850
      End
      Begin VB.Frame Frame2 
         Height          =   5000
         Left            =   240
         TabIndex        =   0
         Top             =   200
         Width           =   7575
         Begin VB.Frame Frame5 
            Height          =   4815
            Left            =   120
            TabIndex        =   1
            Top             =   120
            Width           =   7365
            Begin VB.CheckBox ChkSuprirStIpi 
               Caption         =   "Suprir IcmsSt e Ipi de Outras"
               Height          =   360
               Left            =   4800
               TabIndex        =   327
               Top             =   360
               Width           =   2415
            End
            Begin VB.CheckBox ChkGiaAnterior 
               Caption         =   "GIA Mês Ant foi entregue em Disquete"
               Height          =   350
               Left            =   4080
               TabIndex        =   4
               Top             =   120
               Width           =   3135
            End
            Begin VB.CheckBox ChkCigarro 
               Caption         =   "Estonará Cigarro e Gás do Faturamento"
               Height          =   250
               Left            =   840
               TabIndex        =   2
               Top             =   150
               Width           =   3500
            End
            Begin VB.CheckBox ChkEstorno 
               Caption         =   "Estorno de Débito"
               Height          =   250
               Left            =   840
               TabIndex        =   3
               Top             =   400
               Width           =   3500
            End
            Begin VB.Frame Frame1 
               Caption         =   "NAO APAGAR POIS INTEGRA MODULORENENSAI"
               Height          =   2865
               Left            =   3120
               TabIndex        =   290
               Top             =   5880
               Visible         =   0   'False
               Width           =   3105
               Begin VB.TextBox TxtDatMin 
                  Height          =   285
                  Left            =   210
                  TabIndex        =   301
                  Text            =   "TxtDatMin"
                  Top             =   300
                  Width           =   1305
               End
               Begin VB.TextBox TxtDatMax 
                  Height          =   285
                  Left            =   1680
                  TabIndex        =   300
                  Text            =   "TxtDatMax"
                  Top             =   300
                  Width           =   1305
               End
               Begin VB.ListBox ListaCfopSelecionado 
                  Height          =   270
                  Left            =   240
                  TabIndex        =   299
                  Top             =   660
                  Width           =   1125
               End
               Begin VB.ListBox ListaTipoMovimentoSelecionado 
                  Height          =   270
                  Left            =   1680
                  TabIndex        =   298
                  Top             =   690
                  Width           =   1125
               End
               Begin VB.ListBox ListaDecretoSelecionado 
                  Height          =   270
                  Left            =   210
                  TabIndex        =   297
                  Top             =   1230
                  Width           =   1125
               End
               Begin VB.ListBox ListaFornecedorSelecionado 
                  Height          =   270
                  Left            =   1680
                  TabIndex        =   296
                  Top             =   1200
                  Width           =   1125
               End
               Begin VB.ListBox ListaDestinatarioSelecionado 
                  Height          =   270
                  Left            =   240
                  TabIndex        =   295
                  Top             =   1770
                  Width           =   1155
               End
               Begin VB.ListBox ListaEspecieSelecionado 
                  Height          =   270
                  Left            =   1680
                  TabIndex        =   294
                  Top             =   1740
                  Width           =   1155
               End
               Begin VB.OptionButton OptEcf 
                  Caption         =   "Notas Fiscais"
                  Height          =   250
                  Index           =   0
                  Left            =   60
                  TabIndex        =   293
                  Top             =   2190
                  Width           =   1335
               End
               Begin VB.OptionButton OptEcf 
                  Caption         =   "Ecfs"
                  Height          =   250
                  Index           =   1
                  Left            =   1350
                  TabIndex        =   292
                  Top             =   2190
                  Width           =   765
               End
               Begin VB.OptionButton OptEcf 
                  Caption         =   "Geral"
                  Height          =   250
                  Index           =   2
                  Left            =   2220
                  TabIndex        =   291
                  Top             =   2190
                  Value           =   -1  'True
                  Width           =   795
               End
            End
            Begin Threed.SSCommand CmdBusca 
               Height          =   345
               Left            =   60
               TabIndex        =   137
               Top             =   4350
               Width           =   7185
               _Version        =   65536
               _ExtentX        =   12674
               _ExtentY        =   609
               _StockProps     =   78
               Caption         =   "Buscar Históricos do Mês Anterior"
               ForeColor       =   4210688
            End
            Begin TabDlg.SSTab TabNavegacao 
               Height          =   3555
               Left            =   90
               TabIndex        =   5
               Top             =   720
               Width           =   7185
               _ExtentX        =   12674
               _ExtentY        =   6271
               _Version        =   393216
               Style           =   1
               Tabs            =   6
               TabsPerRow      =   6
               TabHeight       =   520
               TabCaption(0)   =   "OutrosDébitos"
               TabPicture(0)   =   "FrmLivRelApuracao.frx":175E1
               Tab(0).ControlEnabled=   -1  'True
               Tab(0).Control(0)=   "LblGiaRJ1"
               Tab(0).Control(0).Enabled=   0   'False
               Tab(0).Control(1)=   "LblDescApu"
               Tab(0).Control(1).Enabled=   0   'False
               Tab(0).Control(2)=   "LblCodSped"
               Tab(0).Control(2).Enabled=   0   'False
               Tab(0).Control(3)=   "LblTotOutrosDebitos"
               Tab(0).Control(3).Enabled=   0   'False
               Tab(0).Control(4)=   "TxtCodOutrosDebitos(4)"
               Tab(0).Control(4).Enabled=   0   'False
               Tab(0).Control(5)=   "TxtCodOutrosDebitos(6)"
               Tab(0).Control(5).Enabled=   0   'False
               Tab(0).Control(6)=   "TxtCodOutrosDebitos(5)"
               Tab(0).Control(6).Enabled=   0   'False
               Tab(0).Control(7)=   "TxtCodOutrosDebitos(3)"
               Tab(0).Control(7).Enabled=   0   'False
               Tab(0).Control(8)=   "TxtCodOutrosDebitos(2)"
               Tab(0).Control(8).Enabled=   0   'False
               Tab(0).Control(9)=   "TxtCodOutrosDebitos(1)"
               Tab(0).Control(9).Enabled=   0   'False
               Tab(0).Control(10)=   "TxtNomeOutDebitos(6)"
               Tab(0).Control(10).Enabled=   0   'False
               Tab(0).Control(11)=   "TxtOutrosDebitos(6)"
               Tab(0).Control(11).Enabled=   0   'False
               Tab(0).Control(12)=   "TxtOutrosDebitos(4)"
               Tab(0).Control(12).Enabled=   0   'False
               Tab(0).Control(13)=   "TxtNomeOutDebitos(4)"
               Tab(0).Control(13).Enabled=   0   'False
               Tab(0).Control(14)=   "TxtOutrosDebitos(5)"
               Tab(0).Control(14).Enabled=   0   'False
               Tab(0).Control(15)=   "TxtNomeOutDebitos(5)"
               Tab(0).Control(15).Enabled=   0   'False
               Tab(0).Control(16)=   "TxtOutrosDebitos(1)"
               Tab(0).Control(16).Enabled=   0   'False
               Tab(0).Control(17)=   "TxtNomeOutDebitos(1)"
               Tab(0).Control(17).Enabled=   0   'False
               Tab(0).Control(18)=   "TxtOutrosDebitos(2)"
               Tab(0).Control(18).Enabled=   0   'False
               Tab(0).Control(19)=   "TxtNomeOutDebitos(2)"
               Tab(0).Control(19).Enabled=   0   'False
               Tab(0).Control(20)=   "TxtOutrosDebitos(3)"
               Tab(0).Control(20).Enabled=   0   'False
               Tab(0).Control(21)=   "TxtNomeOutDebitos(3)"
               Tab(0).Control(21).Enabled=   0   'False
               Tab(0).ControlCount=   22
               TabCaption(1)   =   "EstornoCréditos"
               TabPicture(1)   =   "FrmLivRelApuracao.frx":175FD
               Tab(1).ControlEnabled=   0   'False
               Tab(1).Control(0)=   "LblGiaRJ2"
               Tab(1).Control(1)=   "Label9"
               Tab(1).Control(2)=   "Label8"
               Tab(1).Control(3)=   "LblTotEstornoCreditos"
               Tab(1).Control(4)=   "TxtCodEstornoCreditos(6)"
               Tab(1).Control(5)=   "TxtCodEstornoCreditos(5)"
               Tab(1).Control(6)=   "TxtCodEstornoCreditos(4)"
               Tab(1).Control(7)=   "TxtCodEstornoCreditos(3)"
               Tab(1).Control(8)=   "TxtCodEstornoCreditos(2)"
               Tab(1).Control(9)=   "TxtCodEstornoCreditos(1)"
               Tab(1).Control(10)=   "TxtNomeEstCreditos(6)"
               Tab(1).Control(11)=   "TxtEstornoCreditos(6)"
               Tab(1).Control(12)=   "TxtEstornoCreditos(4)"
               Tab(1).Control(13)=   "TxtNomeEstCreditos(4)"
               Tab(1).Control(14)=   "TxtEstornoCreditos(5)"
               Tab(1).Control(15)=   "TxtNomeEstCreditos(5)"
               Tab(1).Control(16)=   "TxtEstornoCreditos(1)"
               Tab(1).Control(17)=   "TxtNomeEstCreditos(1)"
               Tab(1).Control(18)=   "TxtEstornoCreditos(2)"
               Tab(1).Control(19)=   "TxtNomeEstCreditos(2)"
               Tab(1).Control(20)=   "TxtEstornoCreditos(3)"
               Tab(1).Control(21)=   "TxtNomeEstCreditos(3)"
               Tab(1).ControlCount=   22
               TabCaption(2)   =   "OutrosCréditos"
               TabPicture(2)   =   "FrmLivRelApuracao.frx":17619
               Tab(2).ControlEnabled=   0   'False
               Tab(2).Control(0)=   "LblGiaRJ3"
               Tab(2).Control(1)=   "Label18"
               Tab(2).Control(2)=   "Label17"
               Tab(2).Control(3)=   "LblOutrosCreditos"
               Tab(2).Control(4)=   "TxtCodOutrosCreditos(6)"
               Tab(2).Control(5)=   "TxtCodOutrosCreditos(5)"
               Tab(2).Control(6)=   "TxtCodOutrosCreditos(4)"
               Tab(2).Control(7)=   "TxtCodOutrosCreditos(3)"
               Tab(2).Control(8)=   "TxtCodOutrosCreditos(2)"
               Tab(2).Control(9)=   "TxtCodOutrosCreditos(1)"
               Tab(2).Control(10)=   "TxtNomeOutCreditos(6)"
               Tab(2).Control(11)=   "TxtOutrosCreditos(6)"
               Tab(2).Control(12)=   "TxtOutrosCreditos(5)"
               Tab(2).Control(13)=   "TxtNomeOutCreditos(5)"
               Tab(2).Control(14)=   "TxtOutrosCreditos(4)"
               Tab(2).Control(15)=   "TxtNomeOutCreditos(4)"
               Tab(2).Control(16)=   "TxtOutrosCreditos(1)"
               Tab(2).Control(17)=   "TxtNomeOutCreditos(1)"
               Tab(2).Control(18)=   "TxtOutrosCreditos(2)"
               Tab(2).Control(19)=   "TxtNomeOutCreditos(2)"
               Tab(2).Control(20)=   "TxtOutrosCreditos(3)"
               Tab(2).Control(21)=   "TxtNomeOutCreditos(3)"
               Tab(2).ControlCount=   22
               TabCaption(3)   =   "EstornoDébitos"
               TabPicture(3)   =   "FrmLivRelApuracao.frx":17635
               Tab(3).ControlEnabled=   0   'False
               Tab(3).Control(0)=   "LblGiaRJ4"
               Tab(3).Control(1)=   "Label21"
               Tab(3).Control(2)=   "Label20"
               Tab(3).Control(3)=   "LblEstornoCredito"
               Tab(3).Control(4)=   "TxtCodEstornoDebitos(6)"
               Tab(3).Control(5)=   "TxtCodEstornoDebitos(5)"
               Tab(3).Control(6)=   "TxtCodEstornoDebitos(4)"
               Tab(3).Control(7)=   "TxtCodEstornoDebitos(3)"
               Tab(3).Control(8)=   "TxtCodEstornoDebitos(2)"
               Tab(3).Control(9)=   "TxtCodEstornoDebitos(1)"
               Tab(3).Control(10)=   "TxtNomeEstDebitos(6)"
               Tab(3).Control(11)=   "TxtEstornoDebitos(6)"
               Tab(3).Control(12)=   "TxtEstornoDebitos(4)"
               Tab(3).Control(13)=   "TxtNomeEstDebitos(4)"
               Tab(3).Control(14)=   "TxtEstornoDebitos(5)"
               Tab(3).Control(15)=   "TxtNomeEstDebitos(5)"
               Tab(3).Control(16)=   "TxtEstornoDebitos(1)"
               Tab(3).Control(17)=   "TxtNomeEstDebitos(1)"
               Tab(3).Control(18)=   "TxtEstornoDebitos(2)"
               Tab(3).Control(19)=   "TxtNomeEstDebitos(2)"
               Tab(3).Control(20)=   "TxtEstornoDebitos(3)"
               Tab(3).Control(21)=   "TxtNomeEstDebitos(3)"
               Tab(3).ControlCount=   22
               TabCaption(4)   =   "DébitosEsp"
               TabPicture(4)   =   "FrmLivRelApuracao.frx":17651
               Tab(4).ControlEnabled=   0   'False
               Tab(4).Control(0)=   "LblGiaRJ5"
               Tab(4).Control(1)=   "Label24"
               Tab(4).Control(2)=   "Label23"
               Tab(4).Control(3)=   "LblDebitosEspeciais"
               Tab(4).Control(4)=   "TxtCodDebitosEsp(6)"
               Tab(4).Control(5)=   "TxtCodDebitosEsp(5)"
               Tab(4).Control(6)=   "TxtCodDebitosEsp(4)"
               Tab(4).Control(7)=   "TxtCodDebitosEsp(3)"
               Tab(4).Control(8)=   "TxtCodDebitosEsp(2)"
               Tab(4).Control(9)=   "TxtCodDebitosEsp(1)"
               Tab(4).Control(10)=   "TxtNomeDebEsp(3)"
               Tab(4).Control(11)=   "TxtDebitosEspeciais(1)"
               Tab(4).Control(12)=   "TxtNomeDebEsp(2)"
               Tab(4).Control(13)=   "TxtDebitosEspeciais(2)"
               Tab(4).Control(14)=   "TxtNomeDebEsp(1)"
               Tab(4).Control(15)=   "TxtDebitosEspeciais(3)"
               Tab(4).Control(16)=   "TxtNomeDebEsp(5)"
               Tab(4).Control(17)=   "TxtDebitosEspeciais(6)"
               Tab(4).Control(18)=   "TxtNomeDebEsp(4)"
               Tab(4).Control(19)=   "TxtDebitosEspeciais(4)"
               Tab(4).Control(20)=   "TxtDebitosEspeciais(5)"
               Tab(4).Control(21)=   "TxtNomeDebEsp(6)"
               Tab(4).ControlCount=   22
               TabCaption(5)   =   "Deduções"
               TabPicture(5)   =   "FrmLivRelApuracao.frx":1766D
               Tab(5).ControlEnabled=   0   'False
               Tab(5).Control(0)=   "Label4"
               Tab(5).Control(1)=   "Label7"
               Tab(5).Control(2)=   "Label27"
               Tab(5).Control(3)=   "LblGiaRJ6"
               Tab(5).Control(4)=   "TxtNomeDeducao(6)"
               Tab(5).Control(5)=   "TxtDeducao(5)"
               Tab(5).Control(6)=   "TxtDeducao(4)"
               Tab(5).Control(7)=   "TxtNomeDeducao(4)"
               Tab(5).Control(8)=   "TxtDeducao(6)"
               Tab(5).Control(9)=   "TxtNomeDeducao(5)"
               Tab(5).Control(10)=   "TxtDeducao(3)"
               Tab(5).Control(11)=   "TxtNomeDeducao(1)"
               Tab(5).Control(12)=   "TxtDeducao(2)"
               Tab(5).Control(13)=   "TxtNomeDeducao(2)"
               Tab(5).Control(14)=   "TxtDeducao(1)"
               Tab(5).Control(15)=   "TxtNomeDeducao(3)"
               Tab(5).Control(16)=   "TxtCodDeducao(1)"
               Tab(5).Control(17)=   "TxtCodDeducao(2)"
               Tab(5).Control(18)=   "TxtCodDeducao(3)"
               Tab(5).Control(19)=   "TxtCodDeducao(4)"
               Tab(5).Control(20)=   "TxtCodDeducao(5)"
               Tab(5).Control(21)=   "TxtCodDeducao(6)"
               Tab(5).ControlCount=   22
               Begin VB.TextBox TxtCodDeducao 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   6
                  Left            =   -68520
                  MaxLength       =   5
                  TabIndex        =   135
                  Top             =   2650
                  Width           =   585
               End
               Begin VB.TextBox TxtCodDeducao 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   5
                  Left            =   -68520
                  MaxLength       =   5
                  TabIndex        =   132
                  Top             =   2300
                  Width           =   585
               End
               Begin VB.TextBox TxtCodDeducao 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   4
                  Left            =   -68520
                  MaxLength       =   5
                  TabIndex        =   129
                  Top             =   1950
                  Width           =   585
               End
               Begin VB.TextBox TxtCodDeducao 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   3
                  Left            =   -68520
                  MaxLength       =   5
                  TabIndex        =   126
                  Top             =   1600
                  Width           =   585
               End
               Begin VB.TextBox TxtCodDeducao 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   2
                  Left            =   -68520
                  MaxLength       =   5
                  TabIndex        =   123
                  Top             =   1250
                  Width           =   585
               End
               Begin VB.TextBox TxtCodDeducao 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   1
                  Left            =   -68520
                  MaxLength       =   5
                  TabIndex        =   120
                  Top             =   900
                  Width           =   585
               End
               Begin VB.TextBox TxtNomeDeducao 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   3
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   125
                  Top             =   1600
                  Width           =   4875
               End
               Begin VB.TextBox TxtDeducao 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   1
                  Left            =   -74900
                  TabIndex        =   118
                  Top             =   900
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeDeducao 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   2
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   122
                  Top             =   1250
                  Width           =   4875
               End
               Begin VB.TextBox TxtDeducao 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   2
                  Left            =   -74900
                  TabIndex        =   121
                  Top             =   1250
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeDeducao 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   1
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   119
                  Top             =   900
                  Width           =   4875
               End
               Begin VB.TextBox TxtDeducao 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   3
                  Left            =   -74900
                  TabIndex        =   124
                  Top             =   1600
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeDeducao 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   5
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   131
                  Top             =   2300
                  Width           =   4875
               End
               Begin VB.TextBox TxtDeducao 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   6
                  Left            =   -74900
                  TabIndex        =   133
                  Top             =   2650
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeDeducao 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   4
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   128
                  Top             =   1950
                  Width           =   4875
               End
               Begin VB.TextBox TxtDeducao 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   4
                  Left            =   -74900
                  TabIndex        =   127
                  Top             =   1950
                  Width           =   1425
               End
               Begin VB.TextBox TxtDeducao 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   5
                  Left            =   -74900
                  TabIndex        =   130
                  Top             =   2300
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeDeducao 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   6
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   134
                  Top             =   2650
                  Width           =   4875
               End
               Begin VB.TextBox TxtNomeOutDebitos 
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   3
                  Left            =   1560
                  MaxLength       =   255
                  TabIndex        =   16
                  Top             =   1600
                  Width           =   4875
               End
               Begin VB.TextBox TxtOutrosDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   3
                  Left            =   100
                  TabIndex        =   15
                  Top             =   1600
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeOutDebitos 
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   2
                  Left            =   1560
                  MaxLength       =   255
                  TabIndex        =   13
                  Top             =   1250
                  Width           =   4875
               End
               Begin VB.TextBox TxtOutrosDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   2
                  Left            =   100
                  TabIndex        =   12
                  Top             =   1250
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeOutDebitos 
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   1
                  Left            =   1560
                  MaxLength       =   255
                  TabIndex        =   10
                  Top             =   900
                  Width           =   4875
               End
               Begin VB.TextBox TxtOutrosDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   1
                  Left            =   120
                  TabIndex        =   9
                  Top             =   900
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeOutDebitos 
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   5
                  Left            =   1560
                  MaxLength       =   255
                  TabIndex        =   22
                  Top             =   2300
                  Width           =   4875
               End
               Begin VB.TextBox TxtOutrosDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   5
                  Left            =   100
                  TabIndex        =   21
                  Top             =   2300
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeOutDebitos 
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   4
                  Left            =   1560
                  MaxLength       =   255
                  TabIndex        =   19
                  Top             =   1950
                  Width           =   4875
               End
               Begin VB.TextBox TxtOutrosDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   4
                  Left            =   100
                  TabIndex        =   18
                  Top             =   1950
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeEstCreditos 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   3
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   38
                  Top             =   1600
                  Width           =   4875
               End
               Begin VB.TextBox TxtEstornoCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   3
                  Left            =   -74900
                  TabIndex        =   37
                  Top             =   1600
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeEstCreditos 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   2
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   35
                  Top             =   1250
                  Width           =   4875
               End
               Begin VB.TextBox TxtEstornoCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   2
                  Left            =   -74900
                  TabIndex        =   34
                  Top             =   1250
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeEstCreditos 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   1
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   32
                  Top             =   900
                  Width           =   4875
               End
               Begin VB.TextBox TxtEstornoCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   1
                  Left            =   -74900
                  TabIndex        =   31
                  Top             =   900
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeOutCreditos 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   3
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   59
                  Top             =   1600
                  Width           =   4875
               End
               Begin VB.TextBox TxtOutrosCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   3
                  Left            =   -74900
                  TabIndex        =   58
                  Top             =   1600
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeOutCreditos 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   2
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   56
                  Top             =   1250
                  Width           =   4875
               End
               Begin VB.TextBox TxtOutrosCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   2
                  Left            =   -74900
                  TabIndex        =   55
                  Top             =   1250
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeOutCreditos 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   1
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   53
                  Top             =   900
                  Width           =   4875
               End
               Begin VB.TextBox TxtOutrosCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   1
                  Left            =   -74900
                  TabIndex        =   52
                  Top             =   900
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeEstDebitos 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   3
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   81
                  Top             =   1600
                  Width           =   4875
               End
               Begin VB.TextBox TxtEstornoDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   3
                  Left            =   -74900
                  TabIndex        =   80
                  Top             =   1600
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeEstDebitos 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   2
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   78
                  Top             =   1250
                  Width           =   4875
               End
               Begin VB.TextBox TxtEstornoDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   2
                  Left            =   -74900
                  TabIndex        =   77
                  Top             =   1250
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeEstDebitos 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   1
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   75
                  Top             =   900
                  Width           =   4875
               End
               Begin VB.TextBox TxtEstornoDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   1
                  Left            =   -74900
                  TabIndex        =   74
                  Top             =   900
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeEstCreditos 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   5
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   44
                  Top             =   2300
                  Width           =   4875
               End
               Begin VB.TextBox TxtEstornoCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   5
                  Left            =   -74900
                  TabIndex        =   43
                  Top             =   2300
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeEstCreditos 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   4
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   41
                  Top             =   1950
                  Width           =   4875
               End
               Begin VB.TextBox TxtEstornoCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   4
                  Left            =   -74900
                  TabIndex        =   40
                  Top             =   1950
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeOutCreditos 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   4
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   62
                  Top             =   1950
                  Width           =   4875
               End
               Begin VB.TextBox TxtOutrosCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   4
                  Left            =   -74900
                  TabIndex        =   61
                  Top             =   1950
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeOutCreditos 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   5
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   65
                  Top             =   2300
                  Width           =   4875
               End
               Begin VB.TextBox TxtOutrosCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   5
                  Left            =   -74900
                  TabIndex        =   64
                  Top             =   2300
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeEstDebitos 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   5
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   87
                  Top             =   2300
                  Width           =   4875
               End
               Begin VB.TextBox TxtEstornoDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   5
                  Left            =   -74900
                  TabIndex        =   86
                  Top             =   2300
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeEstDebitos 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   4
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   84
                  Top             =   1950
                  Width           =   4875
               End
               Begin VB.TextBox TxtEstornoDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   4
                  Left            =   -74900
                  TabIndex        =   83
                  Top             =   1950
                  Width           =   1425
               End
               Begin VB.TextBox TxtEstornoDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   6
                  Left            =   -74900
                  TabIndex        =   89
                  Top             =   2650
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeEstDebitos 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   6
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   90
                  Top             =   2650
                  Width           =   4875
               End
               Begin VB.TextBox TxtOutrosDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   6
                  Left            =   100
                  TabIndex        =   24
                  Top             =   2650
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeOutDebitos 
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   6
                  Left            =   1560
                  MaxLength       =   255
                  TabIndex        =   25
                  Top             =   2650
                  Width           =   4875
               End
               Begin VB.TextBox TxtEstornoCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   6
                  Left            =   -74900
                  TabIndex        =   46
                  Top             =   2650
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeEstCreditos 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   6
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   47
                  Top             =   2650
                  Width           =   4875
               End
               Begin VB.TextBox TxtOutrosCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   6
                  Left            =   -74900
                  TabIndex        =   67
                  Top             =   2650
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeOutCreditos 
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   6
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   68
                  Top             =   2650
                  Width           =   4875
               End
               Begin VB.TextBox TxtNomeDebEsp 
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   6
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   112
                  Top             =   2650
                  Width           =   4875
               End
               Begin VB.TextBox TxtDebitosEspeciais 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   5
                  Left            =   -74900
                  TabIndex        =   108
                  Top             =   2300
                  Width           =   1425
               End
               Begin VB.TextBox TxtDebitosEspeciais 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   4
                  Left            =   -74900
                  TabIndex        =   105
                  Top             =   1950
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeDebEsp 
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   4
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   106
                  Top             =   1950
                  Width           =   4875
               End
               Begin VB.TextBox TxtDebitosEspeciais 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   6
                  Left            =   -74900
                  TabIndex        =   111
                  Top             =   2650
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeDebEsp 
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   5
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   109
                  Top             =   2300
                  Width           =   4875
               End
               Begin VB.TextBox TxtDebitosEspeciais 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   3
                  Left            =   -74900
                  TabIndex        =   102
                  Top             =   1600
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeDebEsp 
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   1
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   97
                  Top             =   900
                  Width           =   4875
               End
               Begin VB.TextBox TxtDebitosEspeciais 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   2
                  Left            =   -74900
                  TabIndex        =   99
                  Top             =   1250
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeDebEsp 
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   2
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   100
                  Top             =   1250
                  Width           =   4875
               End
               Begin VB.TextBox TxtDebitosEspeciais 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   1
                  Left            =   -74900
                  TabIndex        =   96
                  Top             =   900
                  Width           =   1425
               End
               Begin VB.TextBox TxtNomeDebEsp 
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   3
                  Left            =   -73440
                  MaxLength       =   255
                  TabIndex        =   103
                  Top             =   1600
                  Width           =   4875
               End
               Begin VB.TextBox TxtCodEstornoCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   1
                  Left            =   -68520
                  TabIndex        =   33
                  Top             =   900
                  Width           =   585
               End
               Begin VB.TextBox TxtCodEstornoCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   2
                  Left            =   -68520
                  TabIndex        =   36
                  Top             =   1250
                  Width           =   585
               End
               Begin VB.TextBox TxtCodEstornoCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   3
                  Left            =   -68520
                  TabIndex        =   39
                  Top             =   1600
                  Width           =   585
               End
               Begin VB.TextBox TxtCodEstornoCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   4
                  Left            =   -68520
                  TabIndex        =   42
                  Top             =   1950
                  Width           =   585
               End
               Begin VB.TextBox TxtCodEstornoCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   5
                  Left            =   -68520
                  TabIndex        =   45
                  Top             =   2300
                  Width           =   585
               End
               Begin VB.TextBox TxtCodEstornoCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   6
                  Left            =   -68520
                  TabIndex        =   48
                  Top             =   2650
                  Width           =   585
               End
               Begin VB.TextBox TxtCodOutrosDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   1
                  Left            =   6480
                  MaxLength       =   5
                  TabIndex        =   11
                  Top             =   900
                  Width           =   585
               End
               Begin VB.TextBox TxtCodOutrosDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   2
                  Left            =   6480
                  MaxLength       =   5
                  TabIndex        =   14
                  Top             =   1250
                  Width           =   585
               End
               Begin VB.TextBox TxtCodOutrosDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   3
                  Left            =   6480
                  MaxLength       =   5
                  TabIndex        =   17
                  Top             =   1600
                  Width           =   585
               End
               Begin VB.TextBox TxtCodOutrosDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   5
                  Left            =   6480
                  MaxLength       =   5
                  TabIndex        =   23
                  Top             =   2300
                  Width           =   585
               End
               Begin VB.TextBox TxtCodOutrosDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   6
                  Left            =   6480
                  MaxLength       =   5
                  TabIndex        =   26
                  Top             =   2650
                  Width           =   585
               End
               Begin VB.TextBox TxtCodOutrosCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   1
                  Left            =   -68520
                  MaxLength       =   5
                  TabIndex        =   54
                  Top             =   900
                  Width           =   585
               End
               Begin VB.TextBox TxtCodOutrosCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   2
                  Left            =   -68520
                  MaxLength       =   5
                  TabIndex        =   57
                  Top             =   1250
                  Width           =   585
               End
               Begin VB.TextBox TxtCodOutrosCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   3
                  Left            =   -68520
                  MaxLength       =   5
                  TabIndex        =   60
                  Top             =   1600
                  Width           =   585
               End
               Begin VB.TextBox TxtCodOutrosCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   4
                  Left            =   -68520
                  MaxLength       =   5
                  TabIndex        =   63
                  Top             =   1950
                  Width           =   585
               End
               Begin VB.TextBox TxtCodOutrosCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   5
                  Left            =   -68520
                  MaxLength       =   5
                  TabIndex        =   66
                  Top             =   2300
                  Width           =   585
               End
               Begin VB.TextBox TxtCodOutrosCreditos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   6
                  Left            =   -68520
                  MaxLength       =   5
                  TabIndex        =   69
                  Top             =   2650
                  Width           =   585
               End
               Begin VB.TextBox TxtCodEstornoDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   1
                  Left            =   -68520
                  TabIndex        =   76
                  Top             =   900
                  Width           =   585
               End
               Begin VB.TextBox TxtCodEstornoDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   2
                  Left            =   -68520
                  TabIndex        =   79
                  Top             =   1250
                  Width           =   585
               End
               Begin VB.TextBox TxtCodEstornoDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   3
                  Left            =   -68520
                  TabIndex        =   82
                  Top             =   1600
                  Width           =   585
               End
               Begin VB.TextBox TxtCodEstornoDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   4
                  Left            =   -68520
                  TabIndex        =   85
                  Top             =   1950
                  Width           =   585
               End
               Begin VB.TextBox TxtCodEstornoDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   5
                  Left            =   -68520
                  TabIndex        =   88
                  Top             =   2300
                  Width           =   585
               End
               Begin VB.TextBox TxtCodEstornoDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   285
                  Index           =   6
                  Left            =   -68520
                  TabIndex        =   91
                  Top             =   2650
                  Width           =   585
               End
               Begin VB.TextBox TxtCodDebitosEsp 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   1
                  Left            =   -68520
                  MaxLength       =   5
                  TabIndex        =   98
                  Top             =   900
                  Width           =   585
               End
               Begin VB.TextBox TxtCodDebitosEsp 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   2
                  Left            =   -68520
                  MaxLength       =   5
                  TabIndex        =   101
                  Top             =   1250
                  Width           =   585
               End
               Begin VB.TextBox TxtCodDebitosEsp 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   3
                  Left            =   -68520
                  MaxLength       =   5
                  TabIndex        =   104
                  Top             =   1600
                  Width           =   585
               End
               Begin VB.TextBox TxtCodDebitosEsp 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   4
                  Left            =   -68520
                  MaxLength       =   5
                  TabIndex        =   107
                  Top             =   1950
                  Width           =   585
               End
               Begin VB.TextBox TxtCodDebitosEsp 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   5
                  Left            =   -68520
                  MaxLength       =   5
                  TabIndex        =   110
                  Top             =   2300
                  Width           =   585
               End
               Begin VB.TextBox TxtCodDebitosEsp 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   6
                  Left            =   -68520
                  MaxLength       =   5
                  TabIndex        =   113
                  Top             =   2650
                  Width           =   585
               End
               Begin VB.TextBox TxtCodOutrosDebitos 
                  Alignment       =   1  'Right Justify
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   4
                  Left            =   6480
                  MaxLength       =   5
                  TabIndex        =   20
                  Top             =   1950
                  Width           =   585
               End
               Begin VB.Label LblGiaRJ6 
                  Alignment       =   2  'Center
                  Caption         =   "GIA-RJ"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   -68520
                  TabIndex        =   117
                  Top             =   480
                  Width           =   585
               End
               Begin VB.Label Label27 
                  Alignment       =   2  'Center
                  Caption         =   "Descrição da Apuração"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   -73440
                  TabIndex        =   116
                  Top             =   480
                  Width           =   4875
               End
               Begin VB.Label Label7 
                  Alignment       =   2  'Center
                  Caption         =   "Valor"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   -74880
                  TabIndex        =   115
                  Top             =   480
                  Width           =   1425
               End
               Begin VB.Label Label4 
                  Alignment       =   2  'Center
                  Caption         =   "Deduções de Débitos"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   15.75
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   -1  'True
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H000000FF&
                  Height          =   360
                  Left            =   -74880
                  TabIndex        =   136
                  Top             =   3100
                  Width           =   7005
               End
               Begin VB.Label LblTotOutrosDebitos 
                  Alignment       =   2  'Center
                  Caption         =   "Outros Débitos"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   15.75
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   -1  'True
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H000000C0&
                  Height          =   360
                  Left            =   100
                  TabIndex        =   27
                  Top             =   3100
                  Width           =   7000
               End
               Begin VB.Label LblTotEstornoCreditos 
                  Alignment       =   2  'Center
                  Caption         =   "Estorno de Créditos"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   15.75
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   -1  'True
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H00008000&
                  Height          =   360
                  Left            =   -74900
                  TabIndex        =   289
                  Top             =   3100
                  Width           =   7000
               End
               Begin VB.Label LblOutrosCreditos 
                  Alignment       =   2  'Center
                  Caption         =   "Outros Créditos"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   15.75
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   -1  'True
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H00C00000&
                  Height          =   360
                  Left            =   -74000
                  TabIndex        =   70
                  Top             =   3100
                  Width           =   7000
               End
               Begin VB.Label LblEstornoCredito 
                  Alignment       =   2  'Center
                  Caption         =   "Estorno de Débitos"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   15.75
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   -1  'True
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H00008080&
                  Height          =   360
                  Left            =   -74900
                  TabIndex        =   92
                  Top             =   3100
                  Width           =   7000
               End
               Begin VB.Label LblDebitosEspeciais 
                  Alignment       =   2  'Center
                  Caption         =   "Débitos Especiais"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   15.75
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   -1  'True
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H00004000&
                  Height          =   360
                  Left            =   -74880
                  TabIndex        =   114
                  Top             =   3100
                  Width           =   7005
               End
               Begin VB.Label LblCodSped 
                  Alignment       =   2  'Center
                  Caption         =   "Valor"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   120
                  TabIndex        =   6
                  Top             =   480
                  Width           =   1425
               End
               Begin VB.Label LblDescApu 
                  Alignment       =   2  'Center
                  Caption         =   "Descrição da Apuração"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   1560
                  TabIndex        =   7
                  Top             =   480
                  Width           =   4875
               End
               Begin VB.Label LblGiaRJ1 
                  Alignment       =   2  'Center
                  Caption         =   "GIA-RJ"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   6480
                  TabIndex        =   8
                  Top             =   480
                  Width           =   585
               End
               Begin VB.Label Label8 
                  Alignment       =   2  'Center
                  Caption         =   "Valor"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   -74880
                  TabIndex        =   28
                  Top             =   480
                  Width           =   1425
               End
               Begin VB.Label Label9 
                  Alignment       =   2  'Center
                  Caption         =   "Descrição da Apuração"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   -73440
                  TabIndex        =   29
                  Top             =   480
                  Width           =   4875
               End
               Begin VB.Label LblGiaRJ2 
                  Alignment       =   2  'Center
                  Caption         =   "GIA-RJ"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   -68520
                  TabIndex        =   30
                  Top             =   480
                  Width           =   585
               End
               Begin VB.Label Label17 
                  Alignment       =   2  'Center
                  Caption         =   "Valor"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   -74880
                  TabIndex        =   49
                  Top             =   480
                  Width           =   1425
               End
               Begin VB.Label Label18 
                  Alignment       =   2  'Center
                  Caption         =   "Descrição da Apuração"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   -73440
                  TabIndex        =   50
                  Top             =   480
                  Width           =   4875
               End
               Begin VB.Label LblGiaRJ3 
                  Alignment       =   2  'Center
                  Caption         =   "GIA-RJ"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   -68520
                  TabIndex        =   51
                  Top             =   480
                  Width           =   585
               End
               Begin VB.Label Label20 
                  Alignment       =   2  'Center
                  Caption         =   "Valor"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   -74880
                  TabIndex        =   71
                  Top             =   480
                  Width           =   1425
               End
               Begin VB.Label Label21 
                  Alignment       =   2  'Center
                  Caption         =   "Descrição da Apuração"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   -73440
                  TabIndex        =   72
                  Top             =   480
                  Width           =   4875
               End
               Begin VB.Label LblGiaRJ4 
                  Alignment       =   2  'Center
                  Caption         =   "GIA-RJ"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   -68520
                  TabIndex        =   73
                  Top             =   480
                  Width           =   585
               End
               Begin VB.Label Label23 
                  Alignment       =   2  'Center
                  Caption         =   "Valor"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   -74880
                  TabIndex        =   93
                  Top             =   480
                  Width           =   1425
               End
               Begin VB.Label Label24 
                  Alignment       =   2  'Center
                  Caption         =   "Descrição da Apuração"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   -73440
                  TabIndex        =   94
                  Top             =   480
                  Width           =   4875
               End
               Begin VB.Label LblGiaRJ5 
                  Alignment       =   2  'Center
                  Caption         =   "GIA-RJ"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   -68520
                  TabIndex        =   95
                  Top             =   480
                  Width           =   585
               End
            End
            Begin VB.Image Image1 
               Height          =   585
               Left            =   60
               Picture         =   "FrmLivRelApuracao.frx":17689
               Stretch         =   -1  'True
               Top             =   120
               Width           =   645
            End
         End
      End
      Begin VB.Frame Frame3 
         Height          =   5400
         Left            =   7920
         TabIndex        =   138
         Top             =   200
         Width           =   3555
         Begin VB.Frame FraValores 
            Enabled         =   0   'False
            Height          =   5400
            Left            =   0
            TabIndex        =   329
            Top             =   300
            Width           =   3555
            Begin VB.TextBox TxtFcpEntrada 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1700
               TabIndex        =   341
               Top             =   1575
               Width           =   1750
            End
            Begin VB.TextBox TxtFcpSaida 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1700
               TabIndex        =   333
               Top             =   435
               Width           =   1750
            End
            Begin VB.TextBox TxtOutCreditos 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1700
               TabIndex        =   347
               Top             =   2430
               Width           =   1750
            End
            Begin VB.TextBox TxtAjOutrosCreditos 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1700
               TabIndex        =   345
               Top             =   2145
               Width           =   1750
            End
            Begin VB.TextBox TxtAjOutrosDebitos 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1700
               TabIndex        =   337
               Top             =   1005
               Width           =   1750
            End
            Begin VB.TextBox TxtImpostoEntradaSimples 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1700
               TabIndex        =   349
               Top             =   2715
               Width           =   1750
            End
            Begin VB.TextBox TxtImpostoEntrada 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1700
               TabIndex        =   339
               Top             =   1860
               Width           =   1750
            End
            Begin VB.TextBox TxtImpostoSaida 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1700
               TabIndex        =   331
               Top             =   720
               Width           =   1750
            End
            Begin VB.TextBox TxtSaldoCredorAnt 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1700
               TabIndex        =   351
               Top             =   3000
               Width           =   1750
            End
            Begin VB.TextBox TxtSaldoCredorST 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1700
               TabIndex        =   359
               Top             =   4140
               Width           =   1750
            End
            Begin VB.TextBox TxtImpostoRecolher 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1700
               TabIndex        =   363
               Top             =   4710
               Width           =   1750
            End
            Begin VB.TextBox TxtSaldoDevedorST 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1700
               TabIndex        =   355
               Top             =   3570
               Width           =   1750
            End
            Begin VB.TextBox TxtSaldoCredor 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1700
               TabIndex        =   357
               Top             =   3855
               Width           =   1750
            End
            Begin VB.TextBox TxtPreEstimativa 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1700
               TabIndex        =   361
               Top             =   4425
               Width           =   1750
            End
            Begin VB.TextBox TxtSaldoDevedor 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1700
               TabIndex        =   353
               Top             =   3285
               Width           =   1750
            End
            Begin VB.Label LblFcpEntradaZero 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00ECFFED&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   -1500
               TabIndex        =   388
               Top             =   150
               Width           =   1750
            End
            Begin VB.Label LblFcpSaidaZero 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00ECFFED&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   -1500
               TabIndex        =   387
               Top             =   0
               Width           =   1750
            End
            Begin VB.Label LblImpostoEntrada 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00ECFFFF&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1700
               TabIndex        =   343
               Top             =   1290
               Width           =   1750
            End
            Begin VB.Label LblImpostoEntrada_1 
               AutoSize        =   -1  'True
               Caption         =   "Imp.Entradas+Fcp :"
               Height          =   210
               Left            =   90
               TabIndex        =   342
               Top             =   1290
               Width           =   1380
            End
            Begin VB.Label LblImpostoSaida 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00ECFFFF&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1700
               TabIndex        =   335
               Top             =   150
               Width           =   1750
            End
            Begin VB.Label LblImpostoSaida_1 
               AutoSize        =   -1  'True
               Caption         =   "Imp.Saídas+Fcp :"
               Height          =   210
               Left            =   90
               TabIndex        =   334
               Top             =   150
               Width           =   1230
            End
            Begin VB.Label LblFcpEnt 
               AutoSize        =   -1  'True
               Caption         =   "Fcp de Entrada :"
               Height          =   210
               Left            =   90
               TabIndex        =   340
               Top             =   1575
               Width           =   1185
            End
            Begin VB.Label LblFcpSai 
               AutoSize        =   -1  'True
               Caption         =   "Fcp de Saída :"
               Height          =   210
               Left            =   90
               TabIndex        =   332
               Top             =   435
               Width           =   1035
            End
            Begin VB.Label LblOutCreditos 
               AutoSize        =   -1  'True
               Caption         =   "Outros Creditos :"
               Height          =   210
               Left            =   60
               TabIndex        =   346
               Top             =   2430
               Width           =   1230
            End
            Begin VB.Label LblAjOutrosCreditos 
               AutoSize        =   -1  'True
               Caption         =   "Aj.Outros Creditos :"
               Height          =   210
               Left            =   60
               TabIndex        =   344
               Top             =   2145
               Width           =   1425
            End
            Begin VB.Label LblAjOutrosDebitos 
               AutoSize        =   -1  'True
               Caption         =   "Aj.Outros Debitos :"
               Height          =   210
               Left            =   90
               TabIndex        =   336
               Top             =   1005
               Width           =   1365
            End
            Begin VB.Label LblImpostoEntradaSimples 
               AutoSize        =   -1  'True
               Caption         =   "Imp.Entradas Simples:"
               Height          =   210
               Left            =   60
               TabIndex        =   348
               Top             =   2715
               Width           =   1575
            End
            Begin VB.Label LblImpostoEntrada_0 
               AutoSize        =   -1  'True
               Caption         =   "Imposto Entradas :"
               Height          =   210
               Left            =   90
               TabIndex        =   338
               Top             =   1860
               Width           =   1335
            End
            Begin VB.Label LblImpostoSaida_0 
               AutoSize        =   -1  'True
               Caption         =   "Imposto Saídas :"
               Height          =   210
               Left            =   90
               TabIndex        =   330
               Top             =   720
               Width           =   1185
            End
            Begin VB.Label LblSaldoCredorAnt 
               AutoSize        =   -1  'True
               Caption         =   "Sdo Credor Mês Ant :"
               Height          =   195
               Left            =   60
               TabIndex        =   350
               Top             =   3000
               Width           =   1515
            End
            Begin VB.Label LblSaldoCredorST 
               AutoSize        =   -1  'True
               Caption         =   "Saldo Credor ST:"
               Height          =   195
               Left            =   60
               TabIndex        =   358
               Top             =   4140
               Width           =   1215
            End
            Begin VB.Label LblImpostoRecolher 
               AutoSize        =   -1  'True
               Caption         =   "Imposto a Recolher :"
               Height          =   195
               Left            =   60
               TabIndex        =   362
               Top             =   4710
               Width           =   1470
            End
            Begin VB.Label LblSaldoDevedorST 
               AutoSize        =   -1  'True
               Caption         =   "Saldo Devedor ST:"
               Height          =   195
               Left            =   60
               TabIndex        =   354
               Top             =   3570
               Width           =   1365
            End
            Begin VB.Label LblSaldo_Credor 
               AutoSize        =   -1  'True
               Caption         =   "Saldo Credor :"
               Height          =   195
               Left            =   60
               TabIndex        =   356
               Top             =   3855
               Width           =   1005
            End
            Begin VB.Label LblPreEstimativa 
               AutoSize        =   -1  'True
               Caption         =   "Pré Estimativa :"
               Height          =   195
               Left            =   60
               TabIndex        =   360
               Top             =   4425
               Width           =   1095
            End
            Begin VB.Label LblSaldo_Devedor 
               AutoSize        =   -1  'True
               Caption         =   "Saldo Devedor :"
               Height          =   195
               Left            =   60
               TabIndex        =   352
               Top             =   3285
               Width           =   1155
            End
         End
         Begin VB.ListBox ListaEmpresa 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   780
            Left            =   120
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   140
            Top             =   330
            Visible         =   0   'False
            Width           =   3000
         End
         Begin VB.CheckBox ChkTodos 
            Caption         =   "Check1"
            Height          =   210
            Left            =   160
            TabIndex        =   288
            ToolTipText     =   "Marcar e Desmarcar Todos"
            Top             =   120
            Visible         =   0   'False
            Width           =   160
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   139
            Top             =   100
            Visible         =   0   'False
            Width           =   3000
         End
      End
      Begin VB.TextBox TxtUltPagina 
         Alignment       =   1  'Right Justify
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
         Left            =   6600
         MaxLength       =   10
         TabIndex        =   142
         Top             =   5250
         Width           =   1200
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   285
         Left            =   300
         Top             =   5250
         Visible         =   0   'False
         Width           =   5000
         _ExtentX        =   8811
         _ExtentY        =   503
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   192
         Picture         =   "FrmLivRelApuracao.frx":17993
         FillStyle       =   1
         CaptionStyle    =   1
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   60
         Top             =   5940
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
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "&Próxima Pagina :"
         Height          =   195
         Left            =   5400
         TabIndex        =   141
         Top             =   5250
         Width           =   1185
      End
   End
End
Attribute VB_Name = "FrmLivRelApuracao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Function DeleteMenu Lib "user32" (ByVal hMenu As Long, ByVal nPosition As Long, ByVal wFlags As Long) As Long
Private Declare Function GetSystemMenu Lib "user32" (ByVal hwnd As Long, ByVal bRevert As Long) As Long

Private Const MF_BYPOSITION = &H400&

Dim Codigo As String
Dim DatMax As String
Dim DatMaxSql As String
Dim DatMin As String
Dim DatMinSql As String
Dim DatProxSql As String
Dim Periodo As String

Dim ImpostoSaiIcms As Double
Dim ValorIcmsDifal As Double
Dim ImpostoEntIcms As Double
Dim AjOutrosCreditos As Double
Dim NomeAjOutrosCreditos As String
Dim AjOutrosCreditosPresumido As Double
Dim NomeAjOutrosCreditosPresumido As String
Dim ImpostoEntSimplesIcms As Double
Dim NomeImpostoEntSimplesIcms As String

Dim OutrosDebitos As Double
Dim EstornoCreditos As Double
Dim OutrosCreditos As Double
Dim EstornoDebitos As Double
Dim DebitosEspeciais As Double
Dim Deducao As Double

Dim TabelaCriada As String
Dim UF As String

Dim StatusBotao As Integer
Dim ImpostoCalculado As Double
Dim Titulo As String

Dim FcpSaida As Double
Dim FcpEntrada As Double

Dim RelRo As Boolean
Dim RioLog As String
'********************************************************************************************************************************
'************************************************** ITEM ************************************************************************
'********************************************************************************************************************************
Dim TipoSel As String
Dim ColunaItemSel As String
Dim WithEvents TblGridLivCodApuracaoVr As Recordset
Attribute TblGridLivCodApuracaoVr.VB_VarHelpID = -1
'********************************************************************************************************************************
'************************************************* E115 *************************************************************************
'********************************************************************************************************************************
Dim ColunaE115Sel As String
Dim WithEvents TblGridLivCodApuracaoE115 As Recordset
Attribute TblGridLivCodApuracaoE115.VB_VarHelpID = -1
'********************************************************************************************************************************
Dim Regime As String
'********************************************************************************************************************************
Dim FcpSaidaBase As Double
Dim FcpEntradaBase As Double
'********************************************************************************************************************************

Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    FraSped.Visible = False
    FraSped.Top = 0
    FraSped.Left = 50
    '****************************************************************************************************************************
    Fra_E115.Visible = False
    Fra_E115.Top = 0
    Fra_E115.Left = 50
    '****************************************************************************************************************************
    FraValores.Top = 0
    '****************************************************************************************************************************
    If EmpresaUF = "RS" Then
        CmdApuracaoSt.Visible = True
        CmdApuracaoSt.Width = 1585
        CmdApuracaoSt.Width = 1585
        CmdSped.Width = 1585
        CmdSpedE115.Width = 1585
        CmdFiltrar.Width = 1585
        CmdImpOk.Width = 1585
        CmdP9.Width = 1585
        CmdImpCancel.Width = 1585
        CmdApuracaoSt.Left = 140
        CmdSped.Left = 140 + 1585
        CmdSpedE115.Left = 140 + 1585 + 1585
        CmdFiltrar.Left = 140 + 1585 + 1585 + 1585
        CmdImpOk.Left = 140 + 1585 + 1585 + 1585 + 1585
        CmdP9.Left = 140 + 1585 + 1585 + 1585 + 1585 + 1585
        CmdImpCancel.Left = 140 + 1585 + 1585 + 1585 + 1585 + 1585 + 1585
    End If
    '****************************************************************************************************************************
    CmdItem(6).Visible = False
    CmdItem(7).Visible = False
    CmdItem(8).Visible = False
    CmdItem(10).Visible = False
    CmdItem(11).Visible = False
    CmdItem(12).Visible = False
    '****************************************************************************************************************************
    If EmpresaUF = "RO" Then
        CmdItem(7).Visible = True
        CmdItem(8).Visible = True
        CmdItem(10).Visible = True
        CmdItem(11).Visible = True
        CmdItem(7).Left = CmdItem(4).Left + CmdItem(4).Width
        CmdItem(8).Left = CmdItem(7).Left + CmdItem(7).Width
        CmdItem(10).Left = CmdItem(8).Left + CmdItem(8).Width
        CmdItem(11).Left = CmdItem(10).Left + CmdItem(10).Width
    End If
    If EmpresaUF = "GO" Then
        CmdItem(6).Visible = True
        CmdItem(6).Left = CmdItem(4).Left + CmdItem(4).Width
    End If
    If EmpresaUF = "RS" Then
        CmdItem(12).Visible = True
        CmdItem(12).Left = CmdItem(4).Left + CmdItem(4).Width
    End If
    '****************************************************************************************************************************
    LblFcpSaidaZero.Visible = False
    LblFcpEntradaZero.Visible = False
    LblFcpSaidaZero.Left = 1700
    LblFcpSaidaZero.Top = 435
    LblFcpEntradaZero.Left = 1700
    LblFcpEntradaZero.Top = 1575
    '****************************************************************************************************************************
    LblFcpSai.Visible = True
    TxtFcpSaida.Visible = True
    LblImpostoSaida_1.Visible = True
    LblImpostoSaida.Visible = True
    LblFcpEnt.Visible = True
    TxtFcpEntrada.Visible = True
    LblImpostoEntrada_1.Visible = True
    LblImpostoEntrada.Visible = True
   '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    RioLog = MNull(TblConsLivEmpresa("RioLog"))
    If RioLog <> "" Then
        LblIcmsStrecolher.Visible = True
        TxtIcmsStRecolher.Visible = True
        TxtIcmsStObrig.Visible = True
        TxtIcmsStVenc.Visible = True
        TxtIcmsStReceita.Visible = True
    Else
        LblIcmsStrecolher.Visible = False
        TxtIcmsStRecolher.Visible = False
        TxtIcmsStObrig.Visible = False
        TxtIcmsStVenc.Visible = False
        TxtIcmsStReceita.Visible = False
    End If
    '****************************************************************************************************************************
    If App.EXEName = "Sped" Then
       CmdSped.Width = 3750
    End If
    '****************************************************************************************************************************
    CmdOk.Top = CmdSped.Top
    CmdOk.Left = CmdSped.Left
    '****************************************************************************************************************************
    Termometro.Visible = False
    Me.Show: DoEvents
    '****************************************************************************************************************************
    DatMin = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY")
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara
    Periodo = MascRet + " A "
    DatMinSql = MascRetSql
    '****************************************************************************************************************************
    For A = 1 To 31
        If Format(CDate(MascRet) + A, "MMYY") <> Format(CDate(MascRet), "MMYY") Then Exit For
        Final = Format(CDate(MascRet) + A, "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = Final: Mascara
    Periodo = Periodo + MascRet
    DatMaxSql = MascRetSql
    DatMax = MascRet
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = CDate(Final) + 1: Mascara
    DatProxSql = MascRetSql
    '****************************************************************************************************************************
    SQL = "SELECT RegApur FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    If MVal(TblConsLivEmpresa("RegApur")) = 0 Then Regime = "SIMPLES NACIONAL"
    If MVal(TblConsLivEmpresa("RegApur")) = 1 Then Regime = "LUCRO PRESUMIDO"
    If MVal(TblConsLivEmpresa("RegApur")) = 2 Then Regime = "LUCRO REAL"
    Set TblConsLivEmpresa = Nothing
    '****************************************************************************************************************************
    GeraNomeTabelaDestinatario
    '****************************************************************************************************************************
    TabelaTmp = "LivCodApuracaoVrTmp"
    IndiceTmp = "Codigo,Tipo"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
    MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '***************************************************** Item *****************************************************************
    Set TblGridLivCodApuracaoVr = New Recordset
    '****************************************************************************************************************************
    If Desenvolvimento = False Then
        CmdImpOk.Enabled = False
        CmdP9.Enabled = False
    End If
    '****************************************************************************************************************************
    If TabelaExiste("T" + UsuarioCodigo + "_WorkEmpObs") Then
        '************************************************************************************************************************
        On Error GoTo 1000
        '************************************************************************************************************************
        SQL = " SELECT * FROM T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons("Empresa") = TblWorkEmp("Empresa") And TblCons("PerIni") = DatMin And TblCons("PerFin") = DatMax Then
            CmdImpOk.Enabled = True
            CmdP9.Enabled = True
        End If
        '************************************************************************************************************************
1000
        '************************************************************************************************************************
        On Error GoTo 0
        '************************************************************************************************************************
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '********************************************* E115 *************************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "LivCodApuracaoE115Tmp"
    IndiceTmp = "Registro, Sequencia"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* E115 *************************************************************************
    '****************************************************************************************************************************
    Set TblGridLivCodApuracaoE115 = New Recordset
    '****************************************************************************************************************************
    
    FraResumo.Top = 0
    FraResumo.Left = 50
        
    '****************************************************************************************************************************
    FraE112.Top = 0
    FraE112.Left = 0
    FraE112.Visible = False

    FraRelatorio.Top = 1920
    FraRelatorio.Left = 3240
    '****************************************************************************************************************************
    PosicionarGrid
    '****************************************************************************************************************************
    CriarTabelaTmp
    '****************************************************************************************************************************
    Ler_Tabela
    '****************************************************************************************************************************
    Calcular
    '****************************************************************************************************************************
    TxtImpostoRecolher = MFormat(ImpostoCalculado, "999999999999#,##")
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    SQL = "SELECT C.Uf FROM CadEmpresa E,Cep C WHERE E.Cep=C.Codigo AND E.Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    EmpresaUF = TblCons("Uf")
    UF = TblCons("Uf")
    Set TblCons = Nothing
    If VerApur = "FrmLivSped" Then
        VerApur = ""
        CmdResumo_Click
    End If
    '****************************************************************************************************************************
    Calcular
    '****************************************************************************************************************************
End Sub
Private Sub ChTodosRel_Click()
    If ChTodosRel.Value = 0 Then
        For A = 0 To ListaRelatorio.ListCount - 1
            ListaRelatorio.Selected(A) = False
        Next A
    Else
        For A = 0 To ListaRelatorio.ListCount - 1
            ListaRelatorio.Selected(A) = True
        Next A
    End If
    ListaRelatorio.TopIndex = 0
    ListaRelatorio.ListIndex = -1
End Sub
Private Sub CmdCancelImp_Click()
    FraRelatorio.Visible = False
End Sub

Private Sub CmdImpRel_Click()
    '*****************************************************************************************************
    Dim vSelecionado As Boolean
    
    vSelecionado = False
    For A = 0 To ListaRelatorio.ListCount - 1
        If ListaRelatorio.Selected(A) = True Then
            vSelecionado = True
            Exit For
        End If
    Next
    
    If vSelecionado = False Then
        MsgBox "Selecione ao menos um Relatório ...", vbInformation, "Atenção !!!"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    ImprimeRelatorio
    FraRelatorio.Visible = False
    '*****************************************************************************************************
End Sub
Private Sub CmdP9_Click()
    If PLstCount(ListaEmpresa) = 0 Then
        MsgBox UCase("Selecione pelo menos uma Empresa"), vbCritical, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    CmdSped.Enabled = False
    CmdSpedE115.Enabled = False
    CmdFiltrar.Enabled = False
    CmdImpOk.Enabled = False
    CmdP9.Enabled = False
    CmdImpCancel.Enabled = False
    '****************************************************************************************************************************
    RelRo = False
   'If EmpresaUF = "RO" Then
   '    Msg = MsgBox("Para tirar os Relatórios" + Chr(13) + "é nescessário gerar a Apuração" + Chr(13) + "com a inclusão da Energia Eletrica..." + Chr(13) + Chr(13) + "Já fez a Apuração com a Inclusão" + Chr(13) + "de Energia Elétrica para Relatórios ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
   '    If Msg = vbNo Then
   '        '********************************************************************************************************************
   '        CmdSped.Enabled = True
   '        CmdSpedE115.Enabled = True
   '        CmdFiltrar.Enabled = True
   '        CmdImpOK.Enabled = True
   '        CmdP9.Enabled = True
   '        CmdImpCancel.Enabled = True
   '        '********************************************************************************************************************
   '        Exit Sub
   '    End If
   '    RelRo = True
   '    MsgBox "Após a Emissão dos Relatórios" + Chr(13) + "Refaça a apuração nao incluindo" + Chr(13) + "a Energia Elétrica para Relatórios...", vbInformation, "Informação!!!"
   'End If
    '****************************************************************************************************************************
    Empresa = TblWorkEmp("Empresa")
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Criando Tabelas ...": DoEvents
    If TxtUltPagina > 0 Then
        Pagina = TxtUltPagina - 1
    Else
        Pagina = 0
    End If
    '****************************************************************************************************************************
    SQL = " DROP TABLE T" + UsuarioCodigo + "_LivP9EntSaiCfop"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE T" + UsuarioCodigo + "_LivP9EntSaiCfop (" + Chr(13)
    SQL = SQL + " Empresa                        VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " EntSai                         VARCHAR2(10)  ," + Chr(13)
    SQL = SQL + " Cfop                           VARCHAR2(4)   ," + Chr(13)
    SQL = SQL + " ValorContabil                  NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " BaseCalculo                    NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Imposto                        NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Isenta                         NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Outras                         NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " IsentaSemRed                   NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Reducao                        NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Ipi                            NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " IcmsST                         NUMBER(16,4)  )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE T" + UsuarioCodigo + "_LivP9EntSaiCfopTot"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE T" + UsuarioCodigo + "_LivP9EntSaiCfopTot (" + Chr(13)
    SQL = SQL + " Empresa                        VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " EntSai                         VARCHAR2(10)  ," + Chr(13)
    SQL = SQL + " Cfop                           VARCHAR2(25)  ," + Chr(13)
    SQL = SQL + " ValorContabil                  NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " BaseCalculo                    NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Imposto                        NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Isenta                         NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Outras                         NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " IsentaSemRed                   NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Reducao                        NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Ipi                            NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " IcmsST                         NUMBER(16,4)  )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Entradas Cfop ...": DoEvents
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_LivP9EntSaiCfop (" + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " EntSai," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " ValorContabil," + Chr(13)
    SQL = SQL + " BaseCalculo," + Chr(13)
    SQL = SQL + " Imposto," + Chr(13)
    SQL = SQL + " Isenta," + Chr(13)
    SQL = SQL + " Outras," + Chr(13)
    SQL = SQL + " IsentaSemRed," + Chr(13)
    SQL = SQL + " Reducao, " + Chr(13)
    SQL = SQL + " Ipi," + Chr(13)
    SQL = SQL + " IcmsST)" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " G.Empresa," + Chr(13)
    SQL = SQL + MSqlStr("ENTRADAS") + "," + Chr(13)
    SQL = SQL + " F.Cfop" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsBase,0) + NVL(F.IcmsBaseSimples,0) + NVL(F.IcmsSt,0) + NVL(F.IcmsIsento,0) + NVL(F.IcmsOutras,0) + NVL(F.IpiCredito,0))" + "," + Chr(13)
   'Processo - 258373 QUICKACESS
    SQL = SQL + " SUM(NVL(F.IcmsBase,0) + NVL(F.IcmsBaseSimples,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsImposto,0)+NVL(F.IcmsImpostoSimples,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsIsento,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsOutras,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsIsento,0)-NVL(F.ReducaoIcms,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.ReducaoIcms,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IpiCredito,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsST,0))" + Chr(13)
    SQL = SQL + " FROM  EstGems G,EstGemsFiscais F,CadTipoMovimento T, CobDocTipo C" + Chr(13)
    SQL = SQL + " WHERE G.Registro = F.Registro" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEspecie = C.Codigo" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
    SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(DatMin) + " AND " + MSqlDat(DatMax) + Chr(13)
    SQL = SQL + " AND   F.Cfop <> " + MSqlStr("0000") + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + " AND   T.LivrosIcms = 'X' " + Chr(13)
    If EmpresaUF = "RO" And RelRo = False Then
       SQL = SQL + " AND   C.ModeloFiscal NOT IN ('06', '66')" + Chr(13)
    End If
    SQL = SQL + " AND   G.TipoGems IN ('1','2')" + Chr(13)
    SQL = SQL + " GROUP BY G.Empresa,F.Cfop"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Entradas 1.000 ...": DoEvents
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_LivP9EntSaiCfopTot (" + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " EntSai," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " ValorContabil," + Chr(13)
    SQL = SQL + " BaseCalculo," + Chr(13)
    SQL = SQL + " Imposto," + Chr(13)
    SQL = SQL + " Isenta," + Chr(13)
    SQL = SQL + " Outras," + Chr(13)
    SQL = SQL + " IsentaSemRed," + Chr(13)
    SQL = SQL + " Reducao, " + Chr(13)
    SQL = SQL + " Ipi," + Chr(13)
    SQL = SQL + " IcmsST)" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " G.Empresa," + Chr(13)
    SQL = SQL + MSqlStr("ENTRADAS") + "," + Chr(13)
    SQL = SQL + MSqlStr("1.000 DO ESTADO") + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsBase,0) + NVL(F.IcmsBaseSimples,0) + NVL(F.IcmsSt,0) + NVL(F.IcmsIsento,0) + NVL(F.IcmsOutras,0) + NVL(F.IpiCredito,0))" + "," + Chr(13)
   'Processo - 258373 QUICKACESS
    SQL = SQL + " SUM(NVL(F.IcmsBase,0) + NVL(F.IcmsBaseSimples,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsImposto,0)+NVL(F.IcmsImpostoSimples,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsIsento,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsOutras,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsIsento,0)-NVL(F.ReducaoIcms,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.ReducaoIcms,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IpiCredito,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsST,0))" + Chr(13)
    SQL = SQL + " FROM  EstGems G,EstGemsFiscais F,CadTipoMovimento T, CobDocTipo C" + Chr(13)
    SQL = SQL + " WHERE G.Registro = F.Registro" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEspecie = C.Codigo" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
    SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(DatMin) + " AND " + MSqlDat(DatMax) + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN ('1','2')" + Chr(13)
    SQL = SQL + " AND   F.Cfop BETWEEN " + MSqlStr("1000") + " AND " + MSqlStr("1999") + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + " AND   T.LivrosIcms = 'X' " + Chr(13)
    If EmpresaUF = "RO" And RelRo = False Then
       SQL = SQL + " AND   C.ModeloFiscal NOT IN ('06', '66')" + Chr(13)
    End If
    SQL = SQL + " GROUP BY G.Empresa"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Entradas 2.000 ...": DoEvents
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_LivP9EntSaiCfopTot (" + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " EntSai," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " ValorContabil," + Chr(13)
    SQL = SQL + " BaseCalculo," + Chr(13)
    SQL = SQL + " Imposto," + Chr(13)
    SQL = SQL + " Isenta," + Chr(13)
    SQL = SQL + " Outras," + Chr(13)
    SQL = SQL + " IsentaSemRed," + Chr(13)
    SQL = SQL + " Reducao, " + Chr(13)
    SQL = SQL + " Ipi," + Chr(13)
    SQL = SQL + " IcmsST)" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " G.Empresa," + Chr(13)
    SQL = SQL + MSqlStr("ENTRADAS") + "," + Chr(13)
    SQL = SQL + MSqlStr("2.000 DE OUTROS ESTADOS") + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsBase,0) + NVL(F.IcmsBaseSimples,0) + NVL(F.IcmsSt,0) + NVL(F.IcmsIsento,0) + NVL(F.IcmsOutras,0) + NVL(F.IpiCredito,0))" + "," + Chr(13)
   'Processo - 258373 QUICKACESS
    SQL = SQL + " SUM(NVL(F.IcmsBase,0) + NVL(F.IcmsBaseSimples,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsImposto,0)+NVL(F.IcmsImpostoSimples,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsIsento,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsOutras,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsIsento,0)-NVL(F.ReducaoIcms,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.ReducaoIcms,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IpiCredito,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsST,0))" + Chr(13)
    SQL = SQL + " FROM  EstGems G,EstGemsFiscais F,CadTipoMovimento T, CobDocTipo C" + Chr(13)
    SQL = SQL + " WHERE G.Registro = F.Registro" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEspecie = C.Codigo" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
    SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(DatMin) + " AND " + MSqlDat(DatMax) + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN ('1','2')" + Chr(13)
    SQL = SQL + " AND   F.Cfop BETWEEN " + MSqlStr("2000") + " AND " + MSqlStr("2999") + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + " AND   T.LivrosIcms = 'X' " + Chr(13)
    If EmpresaUF = "RO" And RelRo = False Then
       SQL = SQL + " AND   C.ModeloFiscal NOT IN ('06', '66')" + Chr(13)
    End If
    SQL = SQL + " GROUP BY G.Empresa"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Entradas 3.000 ...": DoEvents
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_LivP9EntSaiCfopTot (" + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " EntSai," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " ValorContabil," + Chr(13)
    SQL = SQL + " BaseCalculo," + Chr(13)
    SQL = SQL + " Imposto," + Chr(13)
    SQL = SQL + " Isenta," + Chr(13)
    SQL = SQL + " Outras," + Chr(13)
    SQL = SQL + " IsentaSemRed," + Chr(13)
    SQL = SQL + " Reducao, " + Chr(13)
    SQL = SQL + " Ipi," + Chr(13)
    SQL = SQL + " IcmsST)" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " G.Empresa," + Chr(13)
    SQL = SQL + MSqlStr("ENTRADAS") + "," + Chr(13)
    SQL = SQL + MSqlStr("3.000 DO EXTERIOR") + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsBase,0) + NVL(F.IcmsBaseSimples,0) + NVL(F.IcmsSt,0) + NVL(F.IcmsIsento,0) + NVL(F.IcmsOutras,0) + NVL(F.IpiCredito,0))" + "," + Chr(13)
   'Processo - 258373 QUICKACESS
    SQL = SQL + " SUM(NVL(F.IcmsBase,0) + NVL(F.IcmsBaseSimples,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsImposto,0)+NVL(F.IcmsImpostoSimples,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsIsento,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsOutras,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsIsento,0)-NVL(F.ReducaoIcms,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.ReducaoIcms,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IpiCredito,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(F.IcmsST,0))" + Chr(13)
    SQL = SQL + " FROM  EstGems G,EstGemsFiscais F,CadTipoMovimento T, CobDocTipo C" + Chr(13)
    SQL = SQL + " WHERE G.Registro = F.Registro" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEspecie = C.Codigo" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
    SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(DatMin) + " AND " + MSqlDat(DatMax) + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN ('1','2')" + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + " AND   T.LivrosIcms = 'X' " + Chr(13)
    If EmpresaUF = "RO" And RelRo = False Then
       SQL = SQL + " AND   C.ModeloFiscal NOT IN ('06', '66')" + Chr(13)
    End If
    SQL = SQL + " AND   F.Cfop BETWEEN " + MSqlStr("3000") + " AND " + MSqlStr("3999") + Chr(13)
    SQL = SQL + " GROUP BY G.Empresa"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Saidas Cfop ...": DoEvents
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_LivP9EntSaiCfop (" + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " EntSai," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " ValorContabil," + Chr(13)
    SQL = SQL + " BaseCalculo," + Chr(13)
    SQL = SQL + " Imposto," + Chr(13)
    SQL = SQL + " Isenta," + Chr(13)
    SQL = SQL + " Outras," + Chr(13)
    SQL = SQL + " IsentaSemRed," + Chr(13)
    SQL = SQL + " Reducao, " + Chr(13)
    SQL = SQL + " Ipi," + Chr(13)
    SQL = SQL + " IcmsST)" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + MSqlStr("SAIDAS") + "," + Chr(13)
    SQL = SQL + " Cfop" + "," + Chr(13)
    SQL = SQL + " SUM(ValorContabil)" + "," + Chr(13)
    SQL = SQL + " SUM(IcmsBase)" + "," + Chr(13)
    SQL = SQL + " SUM(Imposto)" + "," + Chr(13)
    SQL = SQL + " SUM(Isenta)" + "," + Chr(13)
    SQL = SQL + " SUM(Outras)" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(IsentaSemRed,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(Reducao,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(IpiCredito,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(IcmsST,0))" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       V.Empresa," + Chr(13)
    SQL = SQL + "       F.Cfop" + "," + Chr(13)
   'SQL = SQL + "       " + " SUM(NVL(F.IcmsBase,0) + NVL(F.IcmsIsento,0) + NVL(F.IcmsOutras,0) + NVL(F.IpiCredito,0) + NVL(F.IcmsST,0))" + "AS ValorContabil," + Chr(13)
   
    SQL = SQL + "       " + " SUM(NVL(F.IcmsBase,0))" + " AS IcmsBase," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsImposto,0))" + " AS Imposto," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsIsento,0))" + " AS Isenta," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsOutras,0))" + " AS Outras," + Chr(13)
    SQL = SQL + "       " + " CASE " + Chr(13)
    SQL = SQL + "       " + "     WHEN F.CFOP IN ('5929', '6929', '7929')THEN" + Chr(13)
    SQL = SQL + "       " + "         0 " + Chr(13)
    SQL = SQL + "       " + "     WHEN F.CST NOT IN ('010', '060', '070')THEN " + Chr(13)
    SQL = SQL + "       " + "         SUM(NVL(F.IcmsIsento,0) - NVL(F.ReducaoIcms,0)) " + Chr(13)
    SQL = SQL + "       " + "     ELSE " + Chr(13)
    SQL = SQL + "       " + "        SUM(NVL(F.IcmsIsento,0)) " + Chr(13)
    SQL = SQL + "       " + "     END AS IsentaSemRed, " + Chr(13)
    SQL = SQL + "       " + " CASE " + Chr(13)
    SQL = SQL + "       " + "     WHEN F.CFOP IN ('5929', '6929', '7929')THEN" + Chr(13)
    SQL = SQL + "       " + "          0 " + Chr(13)
    SQL = SQL + "       " + "     ELSE " + Chr(13)
    SQL = SQL + "       " + "         SUM(NVL(F.ReducaoIcms,0))" + Chr(13)
    SQL = SQL + "       " + "     END AS Reducao, "
    SQL = SQL + "       " + " SUM(NVL(F.IpiCredito,0)) " + " AS IpiCredito, " + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsST,0)) " + " AS IcmsST " + Chr(13)
    SQL = SQL + "       " + " FROM  VendaPedido V,VendaPedidoFiscais F,CadTipoMovimento T" + Chr(13)
    SQL = SQL + "       " + " WHERE V.Registro = F.Registro" + Chr(13)
    SQL = SQL + "       " + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
    SQL = SQL + "       " + " AND   V.DataPedido BETWEEN " + MSqlDat(DatMin) + " AND " + MSqlDat(DatMax) + Chr(13)
    SQL = SQL + "       " + " AND   F.Cfop <> " + MSqlStr("0000") + Chr(13)
    SQL = SQL + "       " + " AND   V.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + "       " + " AND   T.LivrosIcms = 'X' " + Chr(13)
    SQL = SQL + "       " + " AND   V.EntSai IN ('S')" + Chr(13)
    SQL = SQL + "       " + " AND   V.SituacaoDocFiscal NOT IN ('02', '04', '05')" + Chr(13)
    SQL = SQL + "       " + " GROUP BY V.Empresa,F.Cfop, F.Cst" + Chr(13)
    SQL = SQL + "       " + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       " + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       V.Empresa," + Chr(13)
    SQL = SQL + "       F.Cfop" + "," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsBase,0) + NVL(F.IcmsIsento,0) + NVL(F.IcmsOutras,0))" + " AS ValorContabil," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsBase,0))" + " AS BaseCalculo," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsImposto,0))" + " AS Imposto," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsIsento,0))" + " AS Isenta," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsOutras,0))" + " AS Outras," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsIsento,0)-NVL(TO_NUMBER(F.ReducaoIcms),0))" + " AS IsentaSemRed," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(TO_NUMBER(F.ReducaoIcms),0))" + " AS Reducao, " + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IpiCredito,0)) " + " AS IpiCredito, " + Chr(13)
    SQL = SQL + "       " + " 0 " + " AS IcmsST " + Chr(13)
    SQL = SQL + "       " + " FROM  VendaEcf V,VendaEcfFiscais F,CadTipoMovimento T" + Chr(13)
    SQL = SQL + "       " + " WHERE V.Registro = F.Registro" + Chr(13)
    SQL = SQL + "       " + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
    SQL = SQL + "       " + " AND   V.Data BETWEEN " + MSqlDat(DatMin) + " AND " + MSqlDat(DatMax) + Chr(13)
    SQL = SQL + "       " + " AND   F.Cfop <> " + MSqlStr("0000") + Chr(13)
    SQL = SQL + "       " + " AND   V.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + "       " + " AND   T.LivrosIcms = 'X' " + Chr(13)
    SQL = SQL + "       " + " GROUP BY V.Empresa,F.Cfop" + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " GROUP BY Empresa,Cfop"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Saidas 5.000 ...": DoEvents
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_LivP9EntSaiCfopTot (" + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " EntSai," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " ValorContabil," + Chr(13)
    SQL = SQL + " BaseCalculo," + Chr(13)
    SQL = SQL + " Imposto," + Chr(13)
    SQL = SQL + " Isenta," + Chr(13)
    SQL = SQL + " Outras," + Chr(13)
    SQL = SQL + " IsentaSemRed," + Chr(13)
    SQL = SQL + " Reducao, " + Chr(13)
    SQL = SQL + " Ipi," + Chr(13)
    SQL = SQL + " IcmsST)" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + MSqlStr("SAIDAS") + "," + Chr(13)
    SQL = SQL + MSqlStr("5.000 PARA O ESTADO") + "," + Chr(13)
    SQL = SQL + " SUM(ValorContabil)" + "," + Chr(13)
    SQL = SQL + " SUM(IcmsBase)" + "," + Chr(13)
    SQL = SQL + " SUM(Imposto)" + "," + Chr(13)
    SQL = SQL + " SUM(Isenta)" + "," + Chr(13)
    SQL = SQL + " SUM(Outras)" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(IsentaSemRed,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(Reducao,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(IpiCredito,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(IcmsST,0))" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       V.Empresa," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsBase,0) + NVL(F.IcmsIsento,0) + NVL(F.IcmsOutras,0) + NVL(F.IpiCredito,0) + NVL(F.IcmsST,0))" + " AS ValorContabil," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsBase,0))" + " AS IcmsBase," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsImposto,0))" + " AS Imposto," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsIsento,0))" + " AS Isenta," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsOutras,0))" + " AS Outras," + Chr(13)
    SQL = SQL + "       " + " CASE " + Chr(13)
    SQL = SQL + "       " + "     WHEN F.CST NOT IN ('010', '060', '070')THEN " + Chr(13)
    SQL = SQL + "       " + "         SUM(NVL(F.IcmsIsento,0) - NVL(F.ReducaoIcms,0)) " + Chr(13)
    SQL = SQL + "       " + "     ELSE " + Chr(13)
    SQL = SQL + "       " + "        SUM (NVL(F.IcmsIsento,0)) " + Chr(13)
    SQL = SQL + "       " + "     END AS IsentaSemRed, " + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.ReducaoIcms,0))" + " AS Reducao, " + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IpiCredito,0)) " + " AS IpiCredito, " + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsST,0)) " + " AS IcmsST " + Chr(13)
    SQL = SQL + "       " + " FROM  VendaPedido V,VendaPedidoFiscais F,CadTipoMovimento T" + Chr(13)
    SQL = SQL + "       " + " WHERE V.Registro = F.Registro" + Chr(13)
    SQL = SQL + "       " + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
    SQL = SQL + "       " + " AND   V.DataPedido BETWEEN " + MSqlDat(DatMin) + " AND " + MSqlDat(DatMax) + Chr(13)
    SQL = SQL + "       " + " AND   V.EntSai IN ('S')" + Chr(13)
    SQL = SQL + "       " + " AND   F.Cfop BETWEEN " + MSqlStr("5000") + " AND " + MSqlStr("5999") + Chr(13)
    SQL = SQL + "       " + " AND   F.Cfop <> " + MSqlStr("5929") + Chr(13)
    SQL = SQL + "       " + " AND   V.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + "       " + " AND   T.LivrosIcms = 'X' " + Chr(13)
    SQL = SQL + "       " + " AND   V.SituacaoDocFiscal NOT IN ('02', '04', '05')" + Chr(13)
    SQL = SQL + "       " + " GROUP BY V.Empresa, F.Cst" + Chr(13)
    SQL = SQL + "       " + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       " + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       V.Empresa," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsBase,0) + NVL(F.IcmsIsento,0) + NVL(F.IcmsOutras,0))" + " AS ValorContabil," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsBase,0))" + " AS BaseCalculo," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsImposto,0))" + " AS Imposto," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsIsento,0))" + " AS Isenta," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsOutras,0))" + " AS Outras," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsIsento,0) - NVL(TO_NUMBER(F.ReducaoIcms),0))" + " AS IsentaSemRed," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(TO_NUMBER(F.ReducaoIcms),0))" + " AS Reducao, " + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IpiCredito,0)) " + " AS IpiCredito, " + Chr(13)
    SQL = SQL + "       " + " 0 " + " AS IcmsST " + Chr(13)
    SQL = SQL + "       " + " FROM  VendaEcf V,VendaEcfFiscais F,CadTipoMovimento T" + Chr(13)
    SQL = SQL + "       " + " WHERE V.Registro = F.Registro" + Chr(13)
    SQL = SQL + "       " + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
    SQL = SQL + "       " + " AND   V.Data BETWEEN " + MSqlDat(DatMin) + " AND " + MSqlDat(DatMax) + Chr(13)
    SQL = SQL + "       " + " AND   F.Cfop BETWEEN " + MSqlStr("5000") + " AND " + MSqlStr("5999") + Chr(13)
    SQL = SQL + "       " + " AND   V.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + "       " + " AND   T.LivrosIcms = 'X' " + Chr(13)
    SQL = SQL + "       " + " GROUP BY V.Empresa" + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " GROUP BY Empresa" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Saidas 6.000 ...": DoEvents
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_LivP9EntSaiCfopTot (" + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " EntSai," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " ValorContabil," + Chr(13)
    SQL = SQL + " BaseCalculo," + Chr(13)
    SQL = SQL + " Imposto," + Chr(13)
    SQL = SQL + " Isenta," + Chr(13)
    SQL = SQL + " Outras," + Chr(13)
    SQL = SQL + " IsentaSemRed," + Chr(13)
    SQL = SQL + " Reducao, " + Chr(13)
    SQL = SQL + " Ipi," + Chr(13)
    SQL = SQL + " IcmsST)" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + MSqlStr("SAIDAS") + "," + Chr(13)
    SQL = SQL + MSqlStr("6.000 P/OUTROS ESTADOS") + "," + Chr(13)
    SQL = SQL + " SUM(ValorContabil)" + "," + Chr(13)
    SQL = SQL + " SUM(IcmsBase)" + "," + Chr(13)
    SQL = SQL + " SUM(Imposto)" + "," + Chr(13)
    SQL = SQL + " SUM(Isenta)" + "," + Chr(13)
    SQL = SQL + " SUM(Outras)" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(IsentaSemRed,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(Reducao,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(IpiCredito,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(IcmsST,0))" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       V.Empresa," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsBase,0) + NVL(F.IcmsIsento,0) + NVL(F.IcmsOutras,0) + NVL(F.IpiCredito,0) + NVL(F.IcmsST,0))" + " AS ValorContabil," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsBase,0))" + " AS IcmsBase," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsImposto,0))" + " AS Imposto," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsIsento,0))" + " AS Isenta," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsOutras,0))" + " AS Outras," + Chr(13)
    SQL = SQL + "       " + " CASE " + Chr(13)
    SQL = SQL + "       " + "     WHEN F.CST NOT IN ('010', '060', '070')THEN " + Chr(13)
    SQL = SQL + "       " + "         SUM(NVL(F.IcmsIsento,0) - NVL(F.ReducaoIcms,0)) " + Chr(13)
    SQL = SQL + "       " + "     ELSE " + Chr(13)
    SQL = SQL + "       " + "        SUM (NVL(F.IcmsIsento,0)) " + Chr(13)
    SQL = SQL + "       " + "     END AS IsentaSemRed, " + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.ReducaoIcms,0))" + " AS Reducao, " + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IpiCredito,0)) " + " AS IpiCredito, " + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsST,0)) " + " AS IcmsST " + Chr(13)
    SQL = SQL + "       " + " FROM  VendaPedido V,VendaPedidoFiscais F,CadTipoMovimento T" + Chr(13)
    SQL = SQL + "       " + " WHERE V.Registro = F.Registro" + Chr(13)
    SQL = SQL + "       " + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
    SQL = SQL + "       " + " AND   V.DataPedido BETWEEN " + MSqlDat(DatMin) + " AND " + MSqlDat(DatMax) + Chr(13)
    SQL = SQL + "       " + " AND   V.EntSai IN ('S')" + Chr(13)
    SQL = SQL + "       " + " AND   F.Cfop BETWEEN " + MSqlStr("6000") + " AND " + MSqlStr("6999") + Chr(13)
    SQL = SQL + "       " + " AND   F.Cfop <> " + MSqlStr("6929") + Chr(13)
    SQL = SQL + "       " + " AND   V.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + "       " + " AND   T.LivrosIcms = 'X' " + Chr(13)
    SQL = SQL + "       " + " AND   V.SituacaoDocFiscal NOT IN ('02', '04', '05')" + Chr(13)
    SQL = SQL + "       " + " GROUP BY V.Empresa, F.Cst" + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " GROUP BY Empresa"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Saidas 7.000 ...": DoEvents
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_LivP9EntSaiCfopTot (" + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " EntSai," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " ValorContabil," + Chr(13)
    SQL = SQL + " BaseCalculo," + Chr(13)
    SQL = SQL + " Imposto," + Chr(13)
    SQL = SQL + " Isenta," + Chr(13)
    SQL = SQL + " Outras," + Chr(13)
    SQL = SQL + " IsentaSemRed," + Chr(13)
    SQL = SQL + " Reducao, " + Chr(13)
    SQL = SQL + " Ipi," + Chr(13)
    SQL = SQL + " IcmsST)" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + MSqlStr("SAIDAS") + "," + Chr(13)
    SQL = SQL + MSqlStr("7.000 PARA O EXTERIOR") + "," + Chr(13)
    SQL = SQL + " SUM(ValorContabil)" + "," + Chr(13)
    SQL = SQL + " SUM(IcmsBase)" + "," + Chr(13)
    SQL = SQL + " SUM(Imposto)" + "," + Chr(13)
    SQL = SQL + " SUM(Isenta)" + "," + Chr(13)
    SQL = SQL + " SUM(Outras)" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(IsentaSemRed,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(Reducao,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(IpiCredito,0))" + "," + Chr(13)
    SQL = SQL + " SUM(NVL(IcmsST,0))" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       V.Empresa," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsBase,0) + NVL(F.IcmsIsento,0) + NVL(F.IcmsOutras,0) + NVL(F.IpiCredito,0) + NVL(F.IcmsST,0))" + " AS ValorContabil," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsBase,0))" + " AS IcmsBase," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsImposto,0))" + " AS Imposto," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsIsento,0))" + " AS Isenta," + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsOutras,0))" + " AS Outras," + Chr(13)
    SQL = SQL + "       " + " CASE " + Chr(13)
    SQL = SQL + "       " + "     WHEN F.CST NOT IN ('010', '060', '070')THEN " + Chr(13)
    SQL = SQL + "       " + "         SUM(NVL(F.IcmsIsento,0) - NVL(F.ReducaoIcms,0)) " + Chr(13)
    SQL = SQL + "       " + "     ELSE " + Chr(13)
    SQL = SQL + "       " + "        SUM (NVL(F.IcmsIsento,0)) " + Chr(13)
    SQL = SQL + "       " + "     END AS IsentaSemRed, " + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.ReducaoIcms,0))" + " AS Reducao, " + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IpiCredito,0)) " + " AS IpiCredito, " + Chr(13)
    SQL = SQL + "       " + " SUM(NVL(F.IcmsST,0)) " + " AS IcmsST " + Chr(13)
    SQL = SQL + "       " + " FROM  VendaPedido V,VendaPedidoFiscais F,CadTipoMovimento T" + Chr(13)
    SQL = SQL + "       " + " WHERE V.Registro = F.Registro" + Chr(13)
    SQL = SQL + "       " + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
    SQL = SQL + "       " + " AND   V.DataPedido BETWEEN " + MSqlDat(DatMin) + " AND " + MSqlDat(DatMax) + Chr(13)
    SQL = SQL + "       " + " AND   V.EntSai IN ('S')" + Chr(13)
    SQL = SQL + "       " + " AND   F.Cfop BETWEEN " + MSqlStr("7000") + " AND " + MSqlStr("7999") + Chr(13)
    SQL = SQL + "       " + " AND   F.Cfop <> " + MSqlStr("7929") + Chr(13)
    SQL = SQL + "       " + " AND   V.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + "       " + " AND   T.LivrosIcms = 'X' " + Chr(13)
    SQL = SQL + "       " + " AND   V.SituacaoDocFiscal NOT IN ('02', '04', '05')" + Chr(13)
    SQL = SQL + "       " + " GROUP BY V.Empresa, F.Cst" + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " GROUP BY Empresa"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    GeraResumo
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Difal
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = "LivApuM9.rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivApuM9.rpt") Then Sql_LivApuM9
    '****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = "LivApu5.rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivApu5.rpt") Then Sql_LivApu5
    '****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
    Imprimir.Action = 1
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
   'Rpt = "LivApu5S.rpt"
    '****************************************************************************************************************************
   'Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
   'If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
   'If UCase(Rpt) = UCase("LivApu5S.rpt") Then Sql_LivApu5S
    '****************************************************************************************************************************
   'Imprimir.SQLQuery = SQL
   'Imprimir.Action = 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = "LivApuNew.rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivApuNew.rpt") Then Sql_LivApuNew
    '****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
     '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivApuNew.rpt") Then
       '*************************************************************************************************************************
       RptSub = "LivApuM9_Sub.rpt"
       Imprimir.SubreportToChange = RptSub
       If UCase(RptSub) = UCase("LivApuM9_Sub.rpt") Then Sql_LivApuNew_LivApuM9_Sub
       Imprimir.SQLQuery = SQL
       Imprimir.SubreportToChange = ""
       '*************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    CmdSped.Enabled = True
    CmdSpedE115.Enabled = True
    CmdFiltrar.Enabled = True
    CmdImpOk.Enabled = True
    CmdP9.Enabled = True
    CmdImpCancel.Enabled = True
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivApuM9()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfop.EntSai," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfop.Cfop," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfop.ValorContabil," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfop.BaseCalculo," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfop.Imposto," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfop.Isenta," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfop.Outras," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfop.Ipi," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfop.IcmsSt," + Chr(13)
    SQL = SQL + "         CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "         CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "         CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "         CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "         WorkEmpObs.Pagina," + Chr(13)
    SQL = SQL + "         WorkEmpObs.PerIni," + Chr(13)
    SQL = SQL + "         WorkEmpObs.PerFin" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivP9EntSaiCfop LivP9EntSaiCfop," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs" + Chr(13)
    SQL = SQL + " WHERE LivP9EntSaiCfop.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivP9EntSaiCfop.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " ORDER BY LivP9EntSaiCfop.EntSai Asc," + Chr(13)
    SQL = SQL + "          LivP9EntSaiCfop.Cfop Asc" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivApuNew()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfop.EntSai," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfop.Cfop," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfop.ValorContabil," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfop.BaseCalculo," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfop.Imposto," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfop.Outras," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfop.Isentasemred," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfop.Reducao," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfop.Ipi," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfop.IcmsSt," + Chr(13)
    SQL = SQL + "         CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "         CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "         CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "         CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "         WorkEmpObs.Pagina," + Chr(13)
    SQL = SQL + "         WorkEmpObs.PerIni," + Chr(13)
    SQL = SQL + "         WorkEmpObs.PerFin" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivP9EntSaiCfop LivP9EntSaiCfop," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs" + Chr(13)
    SQL = SQL + " WHERE LivP9EntSaiCfop.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivP9EntSaiCfop.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " ORDER BY LivP9EntSaiCfop.EntSai Asc," + Chr(13)
    SQL = SQL + "          LivP9EntSaiCfop.Cfop Asc" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivApuNew_LivApuM9_Sub()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfopTot.EntSai," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfopTot.Cfop," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfopTot.ValorContabil," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfopTot.BaseCalculo," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfopTot.Imposto," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfopTot.Outras," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfopTot.Isentasemred," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfopTot.Reducao," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfopTot.Ipi," + Chr(13)
    SQL = SQL + "         LivP9EntSaiCfopTot.IcmsSt" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivP9EntSaiCfopTot LivP9EntSaiCfopTot" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Ler_Tabela()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    For A = 0 To ListaEmpresa.ListCount - 1
        If Left(ListaEmpresa.List(A), 2) = TblWorkEmp("Empresa") Then
           ListaEmpresa.Selected(A) = True
        End If
    Next A
    '****************************************************************************************************************************
    TxtUltPagina = "1"
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SomaFcp
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT * FROM LivSaldoApu WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblCons.EOF) Then
        
        TxtNomeOutDebitos(1) = MNull(TblCons("NomeOutDebitos1"))
        TxtNomeOutDebitos(2) = MNull(TblCons("NomeOutDebitos2"))
        TxtNomeOutDebitos(3) = MNull(TblCons("NomeOutDebitos3"))
        TxtNomeOutDebitos(4) = MNull(TblCons("NomeOutDebitos4"))
        TxtNomeOutDebitos(5) = MNull(TblCons("NomeOutDebitos5"))
        TxtNomeOutDebitos(6) = MNull(TblCons("NomeOutDebitos6"))
        
        TxtCodOutrosDebitos(1) = MNull(TblCons("CodOutDebitos1"))
        TxtCodOutrosDebitos(2) = MNull(TblCons("CodOutDebitos2"))
        TxtCodOutrosDebitos(3) = MNull(TblCons("CodOutDebitos3"))
        TxtCodOutrosDebitos(4) = MNull(TblCons("CodOutDebitos4"))
        TxtCodOutrosDebitos(5) = MNull(TblCons("CodOutDebitos5"))
        TxtCodOutrosDebitos(6) = MNull(TblCons("CodOutDebitos6"))
        
        TxtNomeEstCreditos(1) = MNull(TblCons("NomeEstCreditos1"))
        TxtNomeEstCreditos(2) = MNull(TblCons("NomeEstCreditos2"))
        TxtNomeEstCreditos(3) = MNull(TblCons("NomeEstCreditos3"))
        TxtNomeEstCreditos(4) = MNull(TblCons("NomeEstCreditos4"))
        TxtNomeEstCreditos(5) = MNull(TblCons("NomeEstCreditos5"))
        TxtNomeEstCreditos(6) = MNull(TblCons("NomeEstCreditos6"))
        
        TxtCodEstornoCreditos(1) = MNull(TblCons("CodEstCreditos1"))
        TxtCodEstornoCreditos(2) = MNull(TblCons("CodEstCreditos2"))
        TxtCodEstornoCreditos(3) = MNull(TblCons("CodEstCreditos3"))
        TxtCodEstornoCreditos(4) = MNull(TblCons("CodEstCreditos4"))
        TxtCodEstornoCreditos(5) = MNull(TblCons("CodEstCreditos5"))
        TxtCodEstornoCreditos(6) = MNull(TblCons("CodEstCreditos6"))
        
        TxtNomeOutCreditos(1) = MNull(TblCons("NomeOutCreditos1"))
        TxtNomeOutCreditos(2) = MNull(TblCons("NomeOutCreditos2"))
        TxtNomeOutCreditos(3) = MNull(TblCons("NomeOutCreditos3"))
        TxtNomeOutCreditos(4) = MNull(TblCons("NomeOutCreditos4"))
        TxtNomeOutCreditos(5) = MNull(TblCons("NomeOutCreditos5"))
        TxtNomeOutCreditos(6) = MNull(TblCons("NomeOutCreditos6"))
        
        TxtCodOutrosCreditos(1) = MNull(TblCons("CodOutCreditos1"))
        TxtCodOutrosCreditos(2) = MNull(TblCons("CodOutCreditos2"))
        TxtCodOutrosCreditos(3) = MNull(TblCons("CodOutCreditos3"))
        TxtCodOutrosCreditos(4) = MNull(TblCons("CodOutCreditos4"))
        TxtCodOutrosCreditos(5) = MNull(TblCons("CodOutCreditos5"))
        TxtCodOutrosCreditos(6) = MNull(TblCons("CodOutCreditos6"))
        
        TxtNomeEstDebitos(1) = MNull(TblCons("NomeEstDebitos1"))
        TxtNomeEstDebitos(2) = MNull(TblCons("NomeEstDebitos2"))
        TxtNomeEstDebitos(3) = MNull(TblCons("NomeEstDebitos3"))
        TxtNomeEstDebitos(4) = MNull(TblCons("NomeEstDebitos4"))
        TxtNomeEstDebitos(5) = MNull(TblCons("NomeEstDebitos5"))
        TxtNomeEstDebitos(6) = MNull(TblCons("NomeEstDebitos6"))
        
        TxtCodEstornoDebitos(1) = MNull(TblCons("CodEstDebitos1"))
        TxtCodEstornoDebitos(2) = MNull(TblCons("CodEstDebitos2"))
        TxtCodEstornoDebitos(3) = MNull(TblCons("CodEstDebitos3"))
        TxtCodEstornoDebitos(4) = MNull(TblCons("CodEstDebitos4"))
        TxtCodEstornoDebitos(5) = MNull(TblCons("CodEstDebitos5"))
        TxtCodEstornoDebitos(6) = MNull(TblCons("CodEstDebitos6"))
        
        TxtNomeDebEsp(1) = MNull(TblCons("NomeDebEsp1"))
        TxtNomeDebEsp(2) = MNull(TblCons("NomeDebEsp2"))
        TxtNomeDebEsp(3) = MNull(TblCons("NomeDebEsp3"))
        TxtNomeDebEsp(4) = MNull(TblCons("NomeDebEsp4"))
        TxtNomeDebEsp(5) = MNull(TblCons("NomeDebEsp5"))
        TxtNomeDebEsp(6) = MNull(TblCons("NomeDebEsp6"))
        
        TxtCodDebitosEsp(1) = MNull(TblCons("CodDebEsp1"))
        TxtCodDebitosEsp(2) = MNull(TblCons("CodDebEsp2"))
        TxtCodDebitosEsp(3) = MNull(TblCons("CodDebEsp3"))
        TxtCodDebitosEsp(4) = MNull(TblCons("CodDebEsp4"))
        TxtCodDebitosEsp(5) = MNull(TblCons("CodDebEsp5"))
        TxtCodDebitosEsp(6) = MNull(TblCons("CodDebEsp6"))
        
        TxtNomeDeducao(1) = MNull(TblCons("NomeDeducao1"))
        TxtNomeDeducao(2) = MNull(TblCons("NomeDeducao2"))
        TxtNomeDeducao(3) = MNull(TblCons("NomeDeducao3"))
        TxtNomeDeducao(4) = MNull(TblCons("NomeDeducao4"))
        TxtNomeDeducao(5) = MNull(TblCons("NomeDeducao5"))
        TxtNomeDeducao(6) = MNull(TblCons("NomeDeducao6"))
        
        TxtCodDeducao(1) = MNull(TblCons("CodDeducao1"))
        TxtCodDeducao(2) = MNull(TblCons("CodDeducao2"))
        TxtCodDeducao(3) = MNull(TblCons("CodDeducao3"))
        TxtCodDeducao(4) = MNull(TblCons("CodDeducao4"))
        TxtCodDeducao(5) = MNull(TblCons("CodDeducao5"))
        TxtCodDeducao(6) = MNull(TblCons("CodDeducao6"))
        
        
        TxtOutrosDebitos(1) = MFormat(TblCons("OutrosDebitos1"), "999999999999#,##")
        TxtOutrosDebitos(2) = MFormat(TblCons("OutrosDebitos2"), "999999999999#,##")
        TxtOutrosDebitos(3) = MFormat(TblCons("OutrosDebitos3"), "999999999999#,##")
        TxtOutrosDebitos(4) = MFormat(TblCons("OutrosDebitos4"), "999999999999#,##")
        TxtOutrosDebitos(5) = MFormat(TblCons("OutrosDebitos5"), "999999999999#,##")
        TxtOutrosDebitos(6) = MFormat(TblCons("OutrosDebitos6"), "999999999999#,##")
        
        
        TxtEstornoCreditos(1) = MFormat(TblCons("EstornoCreditos1"), "999999999999#,##")
        TxtEstornoCreditos(2) = MFormat(TblCons("EstornoCreditos2"), "999999999999#,##")
        TxtEstornoCreditos(3) = MFormat(TblCons("EstornoCreditos3"), "999999999999#,##")
        TxtEstornoCreditos(4) = MFormat(TblCons("EstornoCreditos4"), "999999999999#,##")
        TxtEstornoCreditos(5) = MFormat(TblCons("EstornoCreditos5"), "999999999999#,##")
        TxtEstornoCreditos(6) = MFormat(TblCons("EstornoCreditos6"), "999999999999#,##")
        
        
        TxtOutrosCreditos(1) = MFormat(TblCons("OutrosCreditos1"), "999999999999#,##")
        TxtOutrosCreditos(2) = MFormat(TblCons("OutrosCreditos2"), "999999999999#,##")
        TxtOutrosCreditos(3) = MFormat(TblCons("OutrosCreditos3"), "999999999999#,##")
        TxtOutrosCreditos(4) = MFormat(TblCons("OutrosCreditos4"), "999999999999#,##")
        TxtOutrosCreditos(5) = MFormat(TblCons("OutrosCreditos5"), "999999999999#,##")
        TxtOutrosCreditos(6) = MFormat(TblCons("OutrosCreditos6"), "999999999999#,##")
        
        
        TxtEstornoDebitos(1) = MFormat(TblCons("EstornoDebitos1"), "999999999999#,##")
        TxtEstornoDebitos(2) = MFormat(TblCons("EstornoDebitos2"), "999999999999#,##")
        TxtEstornoDebitos(3) = MFormat(TblCons("EstornoDebitos3"), "999999999999#,##")
        TxtEstornoDebitos(4) = MFormat(TblCons("EstornoDebitos4"), "999999999999#,##")
        TxtEstornoDebitos(5) = MFormat(TblCons("EstornoDebitos5"), "999999999999#,##")
        TxtEstornoDebitos(6) = MFormat(TblCons("EstornoDebitos6"), "999999999999#,##")
        
        
        TxtDebitosEspeciais(1) = MFormat(TblCons("DebitosEspeciais1"), "999999999999#,##")
        TxtDebitosEspeciais(2) = MFormat(TblCons("DebitosEspeciais2"), "999999999999#,##")
        TxtDebitosEspeciais(3) = MFormat(TblCons("DebitosEspeciais3"), "999999999999#,##")
        TxtDebitosEspeciais(4) = MFormat(TblCons("DebitosEspeciais4"), "999999999999#,##")
        TxtDebitosEspeciais(5) = MFormat(TblCons("DebitosEspeciais5"), "999999999999#,##")
        TxtDebitosEspeciais(6) = MFormat(TblCons("DebitosEspeciais6"), "999999999999#,##")
        
        
        TxtDeducao(1) = MFormat(TblCons("Deducao1"), "999999999999#,##")
        TxtDeducao(2) = MFormat(TblCons("Deducao2"), "999999999999#,##")
        TxtDeducao(3) = MFormat(TblCons("Deducao3"), "999999999999#,##")
        TxtDeducao(4) = MFormat(TblCons("Deducao4"), "999999999999#,##")
        TxtDeducao(5) = MFormat(TblCons("Deducao5"), "999999999999#,##")
        TxtDeducao(6) = MFormat(TblCons("Deducao6"), "999999999999#,##")
        
        
        
        TxtFcpSaida = MFormat(TblCons("FcpSaida"), "999999999999#,##")
        TxtFcpEntrada = MFormat(TblCons("FcpEntrada"), "999999999999#,##")
        
        
        FcpSaida = MVal(TxtFcpSaida)
        FcpEntrada = MVal(TxtFcpEntrada)

        
        ImpostoSaiIcms = MFormat(TblCons("ImpostoSaiIcms"), "999999999999#,##")
       'ImpostoEntIcms = MFormat(TblCons("ImpostoEntIcms") + FcpEntradaBase, "999999999999#,##") 'QUICKACESS 310522
        ImpostoEntIcms = MFormat(TblCons("ImpostoEntIcms"), "999999999999#,##")
        
        ValorIcmsDifal = MFormat(TblCons("ValorIcmsDifal"), "999999999999#,##")
        
        AjOutrosCreditos = MFormat(TblCons("AjOutrosCreditos"), "999999999999#,##")
        NomeAjOutrosCreditos = MNull(TblCons("NomeAjOutrosCreditos"))
        AjOutrosCreditosPresumido = MFormat(TblCons("AjOutrosCreditosPresumido"), "999999999999#,##")
        NomeAjOutrosCreditosPresumido = MNull(TblCons("NomeAjOutrosCreditosPresumido"))
        ImpostoEntSimplesIcms = MFormat(TblCons("ImpostoEntSimplesIcms"), "999999999999#,##")
        NomeImpostoEntSimplesIcms = MNull(TblCons("NomeImpostoEntSimplesIcms"))
        
        
        
        SQL = "SELECT SaldoCredor FROM LivSaldoApu " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND MesAno = " + MSqlStr(MDataAnt(TblWorkEmp("Data")))
        Set TblConsSaldoCredorAnt = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsSaldoCredorAnt.EOF) Then
            TxtSaldoCredorAnt = MFormat(TblConsSaldoCredorAnt("SaldoCredor"), "999999999999#,##")
        End If
        
        
        
        
        
        
        
        
        
        
        
        
        
        TxtSaldoDevedor = MFormat(TblCons("SaldoDevedor"), "999999999999#,##")
        TxtSaldoDevedorST = MFormat(TblCons("SaldoDevedorST"), "999999999999#,##")
        TxtSaldoCredor = MFormat(TblCons("SaldoCredor"), "999999999999#,##")
        TxtSaldoCredorST = MFormat(TblCons("SaldoCredorST"), "999999999999#,##")
        TxtPreEstimativa = MFormat(TblCons("PreEstimativa"), "999999999999#,##")
        TxtImpostoRecolher = MFormat(TblCons("ImpostoRecolher"), "999999999999#,##")
        ImpostoCalculado = MVal(TxtImpostoRecolher)
    End If
    Set TblCons = Nothing
    '***********************************************************
    '***********************************************************
    '***********************************************************
    On Error GoTo 0
    '***********************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '***********************************************************
    DisplayItem
    DisplayE115
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada <> "" Then Exit Sub
    TabelaCriada = "OK"
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivCodApuracaoVrTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivCodApuracaoVrTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "/*+APPEND */" + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  LivCodApuracaoVr" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    FraItemDados.Enabled = True
    '****************************************************************************************************************************
    '********************************************* E115 *************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivCodApuracaoE115Tmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivCodApuracaoE115Tmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "/*+APPEND */" + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivCodApuracaoE115 " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    FraE115Dados.Enabled = True
End Sub
Private Sub Gravar_Tabela()
    '***********************************************************
    Screen.MousePointer = vbHourglass
    '***********************************************************
    SQL = " DELETE LivCodApuracaoVrE112" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Codigo NOT IN (SELECT Sequencia FROM LivCodApuracaoVrTmp)"
    AbreTabela.SqlSELECT (SQL)
    '******************* Item **********************************
    SQL = " DELETE LivCodApuracaoVrE113" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Codigo NOT IN (SELECT Sequencia FROM LivCodApuracaoVrTmp)"
    AbreTabela.SqlSELECT (SQL)
    '******************* Item **********************************
    SQL = "DELETE LivCodApuracaoVr" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    AbreTabela.SqlSELECT (SQL)
    '***********************************************************
    SQL = "INSERT INTO LivCodApuracaoVr" + Chr(13)
    SQL = SQL + " SELECT * FROM LivCodApuracaoVrTmp" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '***********************************************************
    Screen.MousePointer = 0
    '***********************************************************
    If MVal(LblTot(0)) <> 0 Then
        TxtOutrosDebitos(1) = PFormat(MVal(LblTot(0)), "999999999999#,##"): TxtNomeOutDebitos(1) = "OUTROS DÉBITOS CONF.DETALHAMENTO COD.SPED"
    Else
        TxtOutrosDebitos(1) = "0,00": TxtNomeOutDebitos(1) = ""
    End If
    If MVal(LblTot(1)) <> 0 Then
        TxtEstornoCreditos(1) = PFormat(MVal(LblTot(1)), "999999999999#,##"): TxtNomeEstCreditos(1) = "ESTORNO DE CRÉDITOS CONF.DETALHAMENTO COD.SPED"
    Else
        TxtEstornoCreditos(1) = "": TxtNomeEstCreditos(1) = ""
    End If
    If MVal(LblTot(2)) <> 0 Then
        TxtOutrosCreditos(1) = PFormat(MVal(LblTot(2)), "999999999999#,##"): TxtNomeOutCreditos(1) = "OUTROS CRÉDITOS CONF.DETALHAMENTO COD.SPED"
    Else
        TxtOutrosCreditos(1) = "0,00": TxtNomeOutCreditos(1) = ""
    End If
    If MVal(LblTot(3)) <> 0 Then
        TxtEstornoDebitos(1) = PFormat(MVal(LblTot(3)), "999999999999#,##"): TxtNomeEstDebitos(1) = "ESTORNO DE DÉBITOS CONF.DETALHAMENTO COD.SPED"
    Else
        TxtEstornoDebitos(1) = "0,00": TxtNomeEstDebitos(1) = ""
    End If
    
    If MVal(LblTot(7)) <> 0 Then
        TxtDebitosEspeciais(1) = PFormat(MVal(LblTot(7)), "999999999999#,##"): TxtNomeDebEsp(1) = "DÉBITOS ESPECIAIS CONF.DETALHAMENTO COD.SPED"
    Else
        TxtDebitosEspeciais(1) = "0,00": TxtNomeDebEsp(1) = ""
    End If
    
    If MVal(LblTot(6)) <> 0 Then
        TxtDeducao(1) = PFormat(MVal(LblTot(6)), "999999999999#,##"): TxtNomeDeducao(1) = "DEDUÇÕES CONF.DETALHAMENTO COD.SPED"
    Else
        TxtDeducao(1) = "0,00": TxtNomeDeducao(1) = ""
    End If

    
    
    If MVal(LblTot(0)) = 0 Then Pos = 1 Else Pos = 2
    If MVal(LblTot(10)) <> 0 Then
        TxtOutrosDebitos(Pos) = PFormat(MVal(LblTot(10)), "999999999999#,##"): TxtNomeOutDebitos(Pos) = "C197-OUTROS DÉBITOS CONF.DETALHAMENTO COD.SPED"
    Else
        TxtOutrosDebitos(Pos) = "0,00": TxtNomeOutDebitos(Pos) = ""
    End If
    If MVal(LblTot(1)) = 0 Then Pos = 1 Else Pos = 2
    If MVal(LblTot(11)) <> 0 Then
        TxtEstornoCreditos(Pos) = PFormat(MVal(LblTot(11)), "999999999999#,##"): TxtNomeEstCreditos(Pos) = "C197-ESTORNO DE CRÉDITOS CONF.DETALHAMENTO COD.SPED"
    Else
        TxtEstornoCreditos(Pos) = "0,00": TxtNomeEstCreditos(Pos) = ""
    End If
    If MVal(LblTot(2)) = 0 Then Pos = 1 Else Pos = 2
    If MVal(LblTot(12)) <> 0 Then
        TxtOutrosCreditos(Pos) = PFormat(MVal(LblTot(12)), "999999999999#,##"): TxtNomeOutCreditos(Pos) = "C197-OUTROS CRÉDITOS CONF.DETALHAMENTO COD.SPED"
    Else
        TxtOutrosCreditos(Pos) = "0,00": TxtNomeOutCreditos(Pos) = ""
    End If
    If MVal(LblTot(3)) = 0 Then Pos = 1 Else Pos = 2
    If MVal(LblTot(13)) <> 0 Then
        TxtEstornoDebitos(Pos) = PFormat(MVal(LblTot(13)), "999999999999#,##"): TxtNomeEstDebitos(Pos) = "C197-ESTORNO DE DÉBITOS CONF.DETALHAMENTO COD.SPED"
    Else
        TxtEstornoDebitos(Pos) = "0,00": TxtNomeEstDebitos(Pos) = ""
    End If
    If MVal(LblTot(7)) = 0 Then Pos = 1 Else Pos = 2
    If MVal(LblTot(17)) <> 0 Then
        TxtDebitosEspeciais(Pos) = PFormat(MVal(LblTot(17)), "999999999999#,##"): TxtNomeDebEsp(Pos) = "C197-DÉBITOS ESPECIAIS CONF.DETALHAMENTO COD.SPED"
    Else
        TxtDebitosEspeciais(Pos) = "0,00": TxtNomeDebEsp(Pos) = ""
    End If
    If MVal(LblTot(6)) = 0 Then Pos = 1 Else Pos = 2
    If MVal(LblTot(16)) <> 0 Then
        TxtDeducao(Pos) = PFormat(MVal(LblTot(16)), "999999999999#,##"): TxtNomeDeducao(Pos) = "C197-DEDUÇÕES CONF.DETALHAMENTO COD.SPED"
    Else
        TxtDeducao(Pos) = "0,00": TxtNomeDeducao(Pos) = ""
    End If

    '***********************************************************
    Calcular
    '***********************************************************
End Sub
Private Sub CmdBusca_Click()
    '****************************************************************************************************************************
    SQL = " SELECT * FROM LivSaldoApu WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(MDataAnt(Format(TblWorkEmp("Data"), "MMYY")))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblCons.EOF) Then
        
        TxtNomeOutDebitos(1) = MNull(TblCons("NomeOutDebitos1"))
        TxtNomeOutDebitos(2) = MNull(TblCons("NomeOutDebitos2"))
        TxtNomeOutDebitos(3) = MNull(TblCons("NomeOutDebitos3"))
        TxtNomeOutDebitos(4) = MNull(TblCons("NomeOutDebitos4"))
        TxtNomeOutDebitos(5) = MNull(TblCons("NomeOutDebitos5"))
        TxtNomeOutDebitos(6) = MNull(TblCons("NomeOutDebitos6"))
        
        TxtCodOutrosDebitos(1) = MNull(TblCons("CodOutDebitos1"))
        TxtCodOutrosDebitos(2) = MNull(TblCons("CodOutDebitos2"))
        TxtCodOutrosDebitos(3) = MNull(TblCons("CodOutDebitos3"))
        TxtCodOutrosDebitos(4) = MNull(TblCons("CodOutDebitos4"))
        TxtCodOutrosDebitos(5) = MNull(TblCons("CodOutDebitos5"))
        TxtCodOutrosDebitos(6) = MNull(TblCons("CodOutDebitos6"))
        
        TxtNomeEstCreditos(1) = MNull(TblCons("NomeEstCreditos1"))
        TxtNomeEstCreditos(2) = MNull(TblCons("NomeEstCreditos2"))
        TxtNomeEstCreditos(3) = MNull(TblCons("NomeEstCreditos3"))
        TxtNomeEstCreditos(4) = MNull(TblCons("NomeEstCreditos4"))
        TxtNomeEstCreditos(5) = MNull(TblCons("NomeEstCreditos5"))
        TxtNomeEstCreditos(6) = MNull(TblCons("NomeEstCreditos6"))
        
        TxtCodEstornoCreditos(1) = MNull(TblCons("CodEstCreditos1"))
        TxtCodEstornoCreditos(2) = MNull(TblCons("CodEstCreditos2"))
        TxtCodEstornoCreditos(3) = MNull(TblCons("CodEstCreditos3"))
        TxtCodEstornoCreditos(4) = MNull(TblCons("CodEstCreditos4"))
        TxtCodEstornoCreditos(5) = MNull(TblCons("CodEstCreditos5"))
        TxtCodEstornoCreditos(6) = MNull(TblCons("CodEstCreditos6"))
        
        TxtNomeOutCreditos(1) = MNull(TblCons("NomeOutCreditos1"))
        TxtNomeOutCreditos(2) = MNull(TblCons("NomeOutCreditos2"))
        TxtNomeOutCreditos(3) = MNull(TblCons("NomeOutCreditos3"))
        TxtNomeOutCreditos(4) = MNull(TblCons("NomeOutCreditos4"))
        TxtNomeOutCreditos(5) = MNull(TblCons("NomeOutCreditos5"))
        TxtNomeOutCreditos(6) = MNull(TblCons("NomeOutCreditos6"))
        
        TxtCodOutrosCreditos(1) = MNull(TblCons("CodOutCreditos1"))
        TxtCodOutrosCreditos(2) = MNull(TblCons("CodOutCreditos2"))
        TxtCodOutrosCreditos(3) = MNull(TblCons("CodOutCreditos3"))
        TxtCodOutrosCreditos(4) = MNull(TblCons("CodOutCreditos4"))
        TxtCodOutrosCreditos(5) = MNull(TblCons("CodOutCreditos5"))
        TxtCodOutrosCreditos(6) = MNull(TblCons("CodOutCreditos6"))
        
        TxtNomeEstDebitos(1) = MNull(TblCons("NomeEstDebitos1"))
        TxtNomeEstDebitos(2) = MNull(TblCons("NomeEstDebitos2"))
        TxtNomeEstDebitos(3) = MNull(TblCons("NomeEstDebitos3"))
        TxtNomeEstDebitos(4) = MNull(TblCons("NomeEstDebitos4"))
        TxtNomeEstDebitos(5) = MNull(TblCons("NomeEstDebitos5"))
        TxtNomeEstDebitos(6) = MNull(TblCons("NomeEstDebitos6"))
        
        TxtCodEstornoDebitos(1) = MNull(TblCons("CodEstDebitos1"))
        TxtCodEstornoDebitos(2) = MNull(TblCons("CodEstDebitos2"))
        TxtCodEstornoDebitos(3) = MNull(TblCons("CodEstDebitos3"))
        TxtCodEstornoDebitos(4) = MNull(TblCons("CodEstDebitos4"))
        TxtCodEstornoDebitos(5) = MNull(TblCons("CodEstDebitos5"))
        TxtCodEstornoDebitos(6) = MNull(TblCons("CodEstDebitos6"))
        
        TxtNomeDebEsp(1) = MNull(TblCons("NomeDebEsp1"))
        TxtNomeDebEsp(2) = MNull(TblCons("NomeDebEsp2"))
        TxtNomeDebEsp(3) = MNull(TblCons("NomeDebEsp3"))
        TxtNomeDebEsp(4) = MNull(TblCons("NomeDebEsp4"))
        TxtNomeDebEsp(5) = MNull(TblCons("NomeDebEsp5"))
        TxtNomeDebEsp(6) = MNull(TblCons("NomeDebEsp6"))
        
        TxtCodDebitosEsp(1) = MNull(TblCons("CodDebEsp1"))
        TxtCodDebitosEsp(2) = MNull(TblCons("CodDebEsp2"))
        TxtCodDebitosEsp(3) = MNull(TblCons("CodDebEsp3"))
        TxtCodDebitosEsp(4) = MNull(TblCons("CodDebEsp4"))
        TxtCodDebitosEsp(5) = MNull(TblCons("CodDebEsp5"))
        TxtCodDebitosEsp(6) = MNull(TblCons("CodDebEsp6"))
        
        TxtNomeDeducao(1) = MNull(TblCons("NomeDeducao1"))
        TxtNomeDeducao(2) = MNull(TblCons("NomeDeducao2"))
        TxtNomeDeducao(3) = MNull(TblCons("NomeDeducao3"))
        TxtNomeDeducao(4) = MNull(TblCons("NomeDeducao4"))
        TxtNomeDeducao(5) = MNull(TblCons("NomeDeducao5"))
        TxtNomeDeducao(6) = MNull(TblCons("NomeDeducao6"))
        
        TxtCodDeducao(1) = MNull(TblCons("CodDeducao1"))
        TxtCodDeducao(2) = MNull(TblCons("CodDeducao2"))
        TxtCodDeducao(3) = MNull(TblCons("CodDeducao3"))
        TxtCodDeducao(4) = MNull(TblCons("CodDeducao4"))
        TxtCodDeducao(5) = MNull(TblCons("CodDeducao5"))
        TxtCodDeducao(6) = MNull(TblCons("CodDeducao6"))

        
    End If
End Sub
Private Sub ChkTodos_Click()
    If ChkTodos.Value = 0 Then
        For A = 0 To ListaEmpresa.ListCount - 1
            ListaEmpresa.Selected(A) = False
        Next A
    Else
        For A = 0 To ListaEmpresa.ListCount - 1
            ListaEmpresa.Selected(A) = True
        Next A
    End If
    ListaEmpresa.TopIndex = 0
    ListaEmpresa.ListIndex = -1
End Sub
Private Sub CmdOk_Click()
    CmdOk.Visible = False
    CmdImpOK_Click
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    If PLstCount(ListaEmpresa) = 0 Then
        MsgBox UCase("Selecione pelo menos uma Empresa"), vbCritical, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    CmdSped.Enabled = False
    CmdSpedE115.Enabled = False
    CmdFiltrar.Enabled = False
    CmdImpOk.Enabled = False
    CmdP9.Enabled = False
    CmdImpCancel.Enabled = False
    '****************************************************************************************************************************
    RelRo = False
   'If EmpresaUF = "RO" Then
   '    Msg = MsgBox("Para tirar os Relatórios" + Chr(13) + "é nescessário gerar a Apuração" + Chr(13) + "com a inclusão da Energia Eletrica..." + Chr(13) + Chr(13) + "Já fez a Apuração com a Inclusão" + Chr(13) + "de Energia Elétrica para Relatórios ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
   '    If Msg = vbNo Then
   '        '********************************************************************************************************************
   '        CmdSped.Enabled = True
   '        CmdSpedE115.Enabled = True
   '        CmdFiltrar.Enabled = True
   '        CmdImpOK.Enabled = True
   '        CmdP9.Enabled = True
   '        CmdImpCancel.Enabled = True
   '        '********************************************************************************************************************
   '        Exit Sub
   '    End If
   '    MsgBox "Após a Emissão dos Relatórios" + Chr(13) + "Refaça a apuração nao incluindo" + Chr(13) + "a Energia Elétrica para Relatórios...", vbInformation, "Informação!!!"
   '    RelRo = True
   'End If
    '****************************************************************************************************************************
    If StatusBotao = 0 Or StatusBotao = 1 Then
        '************************************************************************************************************************
        Titulo = Me.Caption
        '************************************************************************************************************************
        Empresa = TblWorkEmp("Empresa")
        '************************************************************************************************************************
        GeraResumo
        '************************************************************************************************************************
        Me.Caption = Titulo
        '************************************************************************************************************************
        If StatusBotao = 0 Then GoTo 1000
        '************************************************************************************************************************
        StatusBotao = 2
        '************************************************************************************************************************
        Me.Caption = Titulo
        '************************************************************************************************************************
        DoEvents
        '************************************************************************************************************************
        CmdResumo_Click
        '************************************************************************************************************************
        Exit Sub
    End If
    MsgBox "Para exibição correta dos valores nos relatórios e geração do arquivo efetue a apuração sempre nesta sequência:" + Chr(13) + Chr(13) + "1º Filtrar Dados - Buscando Valores;" + Chr(13) + "2º Gravar Valores;" + Chr(13) + "3º Resumo de Apuração.", vbInformation, "Informação!!!"
1000
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    ImprimeRelatorio
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    CmdSped.Enabled = True
    CmdSpedE115.Enabled = True
    CmdFiltrar.Enabled = True
    CmdImpOk.Enabled = True
    CmdP9.Enabled = True
    CmdImpCancel.Enabled = True
    '****************************************************************************************************************************
End Sub
Private Sub GeraResumo()
        '****************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '****************************************************************************************************************************
        Me.Caption = "Gerando Saldo Resumo ..."
        '****************************************************************************************************************************
        'processo 250762
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " SUM(EstGemsFiscais.Fecp) AS Fecp," + Chr(13)
        SQL = SQL + " SUM(EstGemsFiscais.FecpSt) AS FecpSt" + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + "     EstGems," + Chr(13)
        SQL = SQL + "     EstGemsFiscais," + Chr(13)
        SQL = SQL + "     CadFornecedor," + Chr(13)
        SQL = SQL + "     Cep," + Chr(13)
        SQL = SQL + "     CadTipoMovimento," + Chr(13)
        SQL = SQL + "     CobDocTipo" + Chr(13)
        SQL = SQL + " WHERE CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
        SQL = SQL + " AND   CadFornecedor.Cep = Cep.Codigo" + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "EstGems.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "EstGems.EmpresaEntrada") + Chr(13)
        SQL = SQL + " AND   EstGems.Data BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
        SQL = SQL + " AND   EstGems.Registro = EstGemsFiscais.Registro" + Chr(13)
        SQL = SQL + " AND   Estgems.DocumentoEspecie = CobDocTipo.Codigo" + Chr(13)
        SQL = SQL + " AND   CobDocTipo.Fiscal = 'X'" + Chr(13)
        SQL = SQL + " AND   EstGems.Cfop <> " + MSqlStr("9999") + Chr(13)
        SQL = SQL + " AND   EstGems.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms =" + MSqlStr("X") + " )"
        SQL = SQL + " AND   EstGemsFiscais.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
        SQL = SQL + " AND   EstGemsFiscais.Cfop < " + MSqlStr("5000") + Chr(13)
        SQL = SQL + " AND   CadTipoMovimento.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
        If EmpresaUF = "RO" And RelRo = False Then
            SQL = SQL + " AND   CobDocTipo.ModeloFiscal NOT IN ('06', '66')" + Chr(13)
        End If
        Set TblConsFecp = AbreTabela.SqlSELECT(SQL)
        Fecp = 0
        FecpSt = 0
        If Not (TblConsFecp.EOF) Then
            Fecp = MVal(TblConsFecp("Fecp"))
            FecpSt = MVal(TblConsFecp("FecpSt"))
        End If
        Set TblConsFecp = Nothing
        '****************************************************************************************************************************
        SQL = "DROP TABLE  T" + UsuarioCodigo + "_WorkEmpObs"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " CREATE TABLE T" + UsuarioCodigo + "_WorkEmpObs AS " + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa ," + Chr(13)
        SQL = SQL + MSqlNum(Pagina) + " AS Pagina," + Chr(13)
        SQL = SQL + MSqlDat(DatMin) + " AS PerIni," + Chr(13)
        SQL = SQL + MSqlDat(DatMax) + " AS PerFin," + Chr(13)
        SQL = SQL + MSqlStr(Periodo) + " AS Periodo," + Chr(13)
        SQL = SQL + MSqlStr(Val(TxtUltPagina) - 1) + " AS UltPagina" + Chr(13)
        SQL = SQL + " FROM DUAL"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " DELETE LivSaldoApu WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "INSERT INTO LivSaldoApu (" + Chr(13)
        SQL = SQL + " Empresa , " + Chr(13)
        SQL = SQL + " MesAno , " + Chr(13)
        '********* OUTROSDÉBITOS **********
        SQL = SQL + " NomeOutDebitos1 , " + Chr(13)
        SQL = SQL + " NomeOutDebitos2 , " + Chr(13)
        SQL = SQL + " NomeOutDebitos3 , " + Chr(13)
        SQL = SQL + " NomeOutDebitos4 , " + Chr(13)
        SQL = SQL + " NomeOutDebitos5 , " + Chr(13)
        SQL = SQL + " NomeOutDebitos6 , " + Chr(13)
        
        SQL = SQL + " CodOutDebitos1 , " + Chr(13)
        SQL = SQL + " CodOutDebitos2 , " + Chr(13)
        SQL = SQL + " CodOutDebitos3 , " + Chr(13)
        SQL = SQL + " CodOutDebitos4 , " + Chr(13)
        SQL = SQL + " CodOutDebitos5 , " + Chr(13)
        SQL = SQL + " CodOutDebitos6 , " + Chr(13)
        '******** ESTORNOCRÉDITOS *********
        SQL = SQL + " NomeEstCreditos1 , " + Chr(13)
        SQL = SQL + " NomeEstCreditos2 , " + Chr(13)
        SQL = SQL + " NomeEstCreditos3 , " + Chr(13)
        SQL = SQL + " NomeEstCreditos4 , " + Chr(13)
        SQL = SQL + " NomeEstCreditos5 , " + Chr(13)
        SQL = SQL + " NomeEstCreditos6 , " + Chr(13)
        
        SQL = SQL + " CodEstCreditos1 , " + Chr(13)
        SQL = SQL + " CodEstCreditos2 , " + Chr(13)
        SQL = SQL + " CodEstCreditos3 , " + Chr(13)
        SQL = SQL + " CodEstCreditos4 , " + Chr(13)
        SQL = SQL + " CodEstCreditos5 , " + Chr(13)
        SQL = SQL + " CodEstCreditos6 , " + Chr(13)
        '******** OUTROSCRÉDITOS **********
        SQL = SQL + " NomeOutCreditos1 , " + Chr(13)
        SQL = SQL + " NomeOutCreditos2 , " + Chr(13)
        SQL = SQL + " NomeOutCreditos3 , " + Chr(13)
        SQL = SQL + " NomeOutCreditos4 , " + Chr(13)
        SQL = SQL + " NomeOutCreditos5 , " + Chr(13)
        SQL = SQL + " NomeOutCreditos6 , " + Chr(13)
        
        SQL = SQL + " CodOutCreditos1 , " + Chr(13)
        SQL = SQL + " CodOutCreditos2 , " + Chr(13)
        SQL = SQL + " CodOutCreditos3 , " + Chr(13)
        SQL = SQL + " CodOutCreditos4 , " + Chr(13)
        SQL = SQL + " CodOutCreditos5 , " + Chr(13)
        SQL = SQL + " CodOutCreditos6 , " + Chr(13)
        '******** ESTORNODÉBITOS **********
        SQL = SQL + " NomeEstDebitos1 , " + Chr(13)
        SQL = SQL + " NomeEstDebitos2 , " + Chr(13)
        SQL = SQL + " NomeEstDebitos3 , " + Chr(13)
        SQL = SQL + " NomeEstDebitos4 , " + Chr(13)
        SQL = SQL + " NomeEstDebitos5 , " + Chr(13)
        SQL = SQL + " NomeEstDebitos6 , " + Chr(13)
        
        SQL = SQL + " CodEstDebitos1 , " + Chr(13)
        SQL = SQL + " CodEstDebitos2 , " + Chr(13)
        SQL = SQL + " CodEstDebitos3 , " + Chr(13)
        SQL = SQL + " CodEstDebitos4 , " + Chr(13)
        SQL = SQL + " CodEstDebitos5 , " + Chr(13)
        SQL = SQL + " CodEstDebitos6 , " + Chr(13)
        '******** DÉBITOSESP *************
        SQL = SQL + " NomeDebEsp1 , " + Chr(13)
        SQL = SQL + " NomeDebEsp2 , " + Chr(13)
        SQL = SQL + " NomeDebEsp3 , " + Chr(13)
        SQL = SQL + " NomeDebEsp4 , " + Chr(13)
        SQL = SQL + " NomeDebEsp5 , " + Chr(13)
        SQL = SQL + " NomeDebEsp6 , " + Chr(13)
        
        SQL = SQL + " CodDebEsp1 , " + Chr(13)
        SQL = SQL + " CodDebEsp2 , " + Chr(13)
        SQL = SQL + " CodDebEsp3 , " + Chr(13)
        SQL = SQL + " CodDebEsp4 , " + Chr(13)
        SQL = SQL + " CodDebEsp5 , " + Chr(13)
        SQL = SQL + " CodDebEsp6 , " + Chr(13)
        '******** DEDUÇÕES ***************
        SQL = SQL + " NomeDeducao1 , " + Chr(13)
        SQL = SQL + " NomeDeducao2 , " + Chr(13)
        SQL = SQL + " NomeDeducao3 , " + Chr(13)
        SQL = SQL + " NomeDeducao4 , " + Chr(13)
        SQL = SQL + " NomeDeducao5 , " + Chr(13)
        SQL = SQL + " NomeDeducao6 , " + Chr(13)
        
        SQL = SQL + " CodDeducao1 , " + Chr(13)
        SQL = SQL + " CodDeducao2 , " + Chr(13)
        SQL = SQL + " CodDeducao3 , " + Chr(13)
        SQL = SQL + " CodDeducao4 , " + Chr(13)
        SQL = SQL + " CodDeducao5 , " + Chr(13)
        SQL = SQL + " CodDeducao6 , " + Chr(13)
        '********* OUTROSDÉBITOS **********
        SQL = SQL + " OutrosDebitos1 , " + Chr(13)
        SQL = SQL + " OutrosDebitos2 , " + Chr(13)
        SQL = SQL + " OutrosDebitos3 , " + Chr(13)
        SQL = SQL + " OutrosDebitos4 , " + Chr(13)
        SQL = SQL + " OutrosDebitos5 , " + Chr(13)
        SQL = SQL + " OutrosDebitos6 , " + Chr(13)
        SQL = SQL + " OutrosDebitosTot , " + Chr(13)
        '******** ESTORNOCRÉDITOS *********
        SQL = SQL + " EstornoCreditos1 , " + Chr(13)
        SQL = SQL + " EstornoCreditos2 , " + Chr(13)
        SQL = SQL + " EstornoCreditos3 , " + Chr(13)
        SQL = SQL + " EstornoCreditos4 , " + Chr(13)
        SQL = SQL + " EstornoCreditos5 , " + Chr(13)
        SQL = SQL + " EstornoCreditos6 , " + Chr(13)
        SQL = SQL + " EstornoCreditosTot , " + Chr(13)
        '******** OUTROSCRÉDITOS **********
        SQL = SQL + " OutrosCreditos1 , " + Chr(13)
        SQL = SQL + " OutrosCreditos2 , " + Chr(13)
        SQL = SQL + " OutrosCreditos3 , " + Chr(13)
        SQL = SQL + " OutrosCreditos4 , " + Chr(13)
        SQL = SQL + " OutrosCreditos5 , " + Chr(13)
        SQL = SQL + " OutrosCreditos6 , " + Chr(13)
        SQL = SQL + " OutrosCreditosTot , " + Chr(13)
        '******** ESTORNODÉBITOS **********
        SQL = SQL + " EstornoDebitos1 , " + Chr(13)
        SQL = SQL + " EstornoDebitos2 , " + Chr(13)
        SQL = SQL + " EstornoDebitos3 , " + Chr(13)
        SQL = SQL + " EstornoDebitos4 , " + Chr(13)
        SQL = SQL + " EstornoDebitos5 , " + Chr(13)
        SQL = SQL + " EstornoDebitos6 , " + Chr(13)
        SQL = SQL + " EstornoDebitosTot , " + Chr(13)
        '******** DÉBITOSESP *************
        SQL = SQL + " DebitosEspeciais1 , " + Chr(13)
        SQL = SQL + " DebitosEspeciais2 , " + Chr(13)
        SQL = SQL + " DebitosEspeciais3 , " + Chr(13)
        SQL = SQL + " DebitosEspeciais4 , " + Chr(13)
        SQL = SQL + " DebitosEspeciais5 , " + Chr(13)
        SQL = SQL + " DebitosEspeciais6 , " + Chr(13)
        SQL = SQL + " DebitosEspeciaisTot , " + Chr(13)
        '******** DEDUÇÕES ***************
        SQL = SQL + " Deducao1 , " + Chr(13)
        SQL = SQL + " Deducao2 , " + Chr(13)
        SQL = SQL + " Deducao3 , " + Chr(13)
        SQL = SQL + " Deducao4 , " + Chr(13)
        SQL = SQL + " Deducao5 , " + Chr(13)
        SQL = SQL + " Deducao6 , " + Chr(13)
        SQL = SQL + " DeducaoTot , " + Chr(13)
        '******** DEMAISVALORES **********
        SQL = SQL + " FcpSaida , " + Chr(13)
        SQL = SQL + " FcpEntrada , " + Chr(13)
        SQL = SQL + " ImpostoSaiIcms , " + Chr(13)
        SQL = SQL + " ValorIcmsDifal , " + Chr(13)
        SQL = SQL + " ImpostoEntIcms , " + Chr(13)
        SQL = SQL + " AjOutrosCreditos , " + Chr(13)
        SQL = SQL + " NomeAjOutrosCreditos , " + Chr(13)
        SQL = SQL + " AjOutrosCreditosPresumido , " + Chr(13)
        SQL = SQL + " NomeAjOutrosCreditosPresumido , " + Chr(13)
        SQL = SQL + " ImpostoEntSimplesIcms , " + Chr(13)
        SQL = SQL + " NomeImpostoEntSimplesIcms , " + Chr(13)
        '******** SALDOS *****************
        SQL = SQL + " SaldoCredorAnt , " + Chr(13)
        SQL = SQL + " SaldoDevedor , " + Chr(13)
        SQL = SQL + " SaldoDevedorSt , " + Chr(13)
        SQL = SQL + " SaldoCredor , " + Chr(13)
        SQL = SQL + " SaldoCredorSt , " + Chr(13)
        SQL = SQL + " PreEstimativa , " + Chr(13)
        SQL = SQL + " ImpostoRecolher , " + Chr(13)
        SQL = SQL + " TotalDebito , " + Chr(13)
        SQL = SQL + " TotalCredito , " + Chr(13)
        SQL = SQL + " TotalGeralCredito ) " + Chr(13)
        '*********************************
        SQL = SQL + " VALUES ( " + Chr(13)
        '*********************************
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ", " + Chr(13)
        '********* OUTROSDÉBITOS **********
        SQL = SQL + MSqlStr(TxtNomeOutDebitos(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeOutDebitos(2)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeOutDebitos(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeOutDebitos(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeOutDebitos(5)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeOutDebitos(6)) + ", " + Chr(13)
        
        SQL = SQL + MSqlStr(TxtCodOutrosDebitos(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodOutrosDebitos(2)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodOutrosDebitos(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodOutrosDebitos(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodOutrosDebitos(5)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodOutrosDebitos(6)) + ", " + Chr(13)
        '******** ESTORNOCRÉDITOS *********
        SQL = SQL + MSqlStr(TxtNomeEstCreditos(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeEstCreditos(2)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeEstCreditos(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeEstCreditos(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeEstCreditos(5)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeEstCreditos(6)) + ", " + Chr(13)
        
        SQL = SQL + MSqlStr(TxtCodEstornoCreditos(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodEstornoCreditos(2)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodEstornoCreditos(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodEstornoCreditos(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodEstornoCreditos(5)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodEstornoCreditos(6)) + ", " + Chr(13)
        '******** OUTROSCRÉDITOS **********
        SQL = SQL + MSqlStr(TxtNomeOutCreditos(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeOutCreditos(2)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeOutCreditos(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeOutCreditos(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeOutCreditos(5)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeOutCreditos(6)) + ", " + Chr(13)
        
        SQL = SQL + MSqlStr(TxtCodOutrosCreditos(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodOutrosCreditos(2)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodOutrosCreditos(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodOutrosCreditos(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodOutrosCreditos(5)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodOutrosCreditos(6)) + ", " + Chr(13)
        '******** ESTORNODÉBITOS **********
        SQL = SQL + MSqlStr(TxtNomeEstDebitos(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeEstDebitos(2)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeEstDebitos(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeEstDebitos(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeEstDebitos(5)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeEstDebitos(6)) + ", " + Chr(13)
        
        SQL = SQL + MSqlStr(TxtCodEstornoDebitos(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodEstornoDebitos(2)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodEstornoDebitos(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodEstornoDebitos(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodEstornoDebitos(5)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodEstornoDebitos(6)) + ", " + Chr(13)
        '******** DÉBITOSESP *************
        SQL = SQL + MSqlStr(TxtNomeDebEsp(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeDebEsp(2)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeDebEsp(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeDebEsp(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeDebEsp(5)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeDebEsp(6)) + ", " + Chr(13)
        
        SQL = SQL + MSqlStr(TxtCodDebitosEsp(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodDebitosEsp(2)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodDebitosEsp(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodDebitosEsp(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodDebitosEsp(5)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodDebitosEsp(6)) + ", " + Chr(13)
        '******** DEDUÇÕES ***************
        SQL = SQL + MSqlStr(TxtNomeDeducao(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeDeducao(2)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeDeducao(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeDeducao(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeDeducao(5)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtNomeDeducao(6)) + ", " + Chr(13)
        
        SQL = SQL + MSqlStr(TxtCodDeducao(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodDeducao(2)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodDeducao(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodDeducao(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodDeducao(5)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodDeducao(6)) + ", " + Chr(13)
        '********* OUTROSDÉBITOS **********
        SQL = SQL + MSqlNum(MVal(TxtOutrosDebitos(1))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtOutrosDebitos(2))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtOutrosDebitos(3))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtOutrosDebitos(4))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtOutrosDebitos(5))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtOutrosDebitos(6))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(OutrosDebitos)) + ", " + Chr(13)
        '******** ESTORNOCRÉDITOS *********
        SQL = SQL + MSqlNum(MVal(TxtEstornoCreditos(1))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtEstornoCreditos(2))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtEstornoCreditos(3))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtEstornoCreditos(4))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtEstornoCreditos(5))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtEstornoCreditos(6))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(EstornoCreditos)) + ", " + Chr(13)
        '******** OUTROSCRÉDITOS **********
        SQL = SQL + MSqlNum(MVal(TxtOutrosCreditos(1))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtOutrosCreditos(2))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtOutrosCreditos(3))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtOutrosCreditos(4))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtOutrosCreditos(5))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtOutrosCreditos(6))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(OutrosCreditos) + (AjOutrosCreditos - AjOutrosCreditosPresumido) + AjOutrosCreditosPresumido + ImpostoEntSimplesIcms) + ", " + Chr(13)
        '******** ESTORNODÉBITOS **********
        SQL = SQL + MSqlNum(MVal(TxtEstornoDebitos(1))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtEstornoDebitos(2))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtEstornoDebitos(3))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtEstornoDebitos(4))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtEstornoDebitos(5))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtEstornoDebitos(6))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(EstornoDebitos)) + ", " + Chr(13)
        '******** DÉBITOSESP *************
        SQL = SQL + MSqlNum(MVal(TxtDebitosEspeciais(1))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtDebitosEspeciais(2))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtDebitosEspeciais(3))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtDebitosEspeciais(4))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtDebitosEspeciais(5))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtDebitosEspeciais(6))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(DebitosEspeciais)) + ", " + Chr(13)
        '******** DEDUÇÕES ***************
        SQL = SQL + MSqlNum(MVal(TxtDeducao(1))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtDeducao(2))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtDeducao(3))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtDeducao(4))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtDeducao(5))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtDeducao(6))) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(Deducao)) + ", " + Chr(13)
        '******** DEMAISVALORES **********
        SQL = SQL + MSqlNum(MVal(FcpSaida)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(FcpEntrada)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(ImpostoSaiIcms)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtAjOutrosDebitos)) + ", " + Chr(13)
      ' SQL = SQL + MSqlNum(MVal(ImpostoEntIcms + Fecp)) + ", " + Chr(13) 'QUICKACESS
        SQL = SQL + MSqlNum(MVal(ImpostoEntIcms)) + ", " + Chr(13)  'QUICKACESS
        SQL = SQL + MSqlNum(MVal(AjOutrosCreditos)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(NomeAjOutrosCreditos) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(AjOutrosCreditosPresumido)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(NomeAjOutrosCreditosPresumido) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(ImpostoEntSimplesIcms)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(NomeImpostoEntSimplesIcms) + ", " + Chr(13)
        '******** SALDOS *****************
        SQL = SQL + MSqlNum(MVal(TxtSaldoCredorAnt)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtSaldoDevedor)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtSaldoDevedorST)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtSaldoCredor)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtSaldoCredorST)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtPreEstimativa)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(MVal(TxtImpostoRecolher)) + ", " + Chr(13)
        '*********************************
        TotalDebito = ImpostoSaiIcms - Deducao
        SQL = SQL + MSqlNum(MVal(TotalDebito)) + ", " + Chr(13)
        '*********************************
        TotalCredito = ImpostoEntIcms + ImpostoEntSimplesIcms + AjOutrosCreditos
        SQL = SQL + MSqlNum(MVal(TotalCredito)) + ", " + Chr(13)
        '*********************************
        TotaGeralCredito = TotalCredito + MVal(TxtSaldoCredorAnt)
        SQL = SQL + MSqlNum(MVal(TotaGeralCredito)) + ") " + Chr(13)
        '*********************************
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        Screen.MousePointer = 0
        '****************************************************************************************************************************
End Sub
Private Sub CmdImpCancel_Click()
    If StatusBotao <> 0 Then
       MsgBox "Não Gravado Resume da Apuração", vbExclamation, "Atenção !!!"
       CmdResumo_Click
       Exit Sub
    End If
    Unload Me
End Sub
'*********************************************************************************************************************************
Private Sub CmdApuracaoSt_Click()
    Me.Visible = False
    Msg = MsgBox("Chamar a Procedure de Calculo" + Chr(13) + "de Apuração de ST ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
    If Msg = vbYes Then
        '*************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '*************************************************************************************************************************
        SQL = " SELECT Loja FROM VinculoEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblConsEmpVinc = AbreTabela.SqlSELECT(SQL)
        Loja = TblConsEmpVinc("Loja")
        Set TblConsEmpVinc = Nothing
        '****************************************************************************************************************************
'        SQL = " BEGIN "
'        SQL = SQL + " EXECUTE " + CaminhoSistemaTerceiros + ".APURACAO_AJUSTE_ST (" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + "," + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + MSqlNum(Loja) + ")"
'        SQL = SQL + " ;END;"
'        AbreTabela.SqlSELECT (SQL)
        
'        SQL = " EXECUTE " + CaminhoSistemaTerceiros + ".APURACAO_AJUSTE_ST (" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + "," + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + MSqlNum(Loja) + ")"
'        SQLExecutar (SQL)
'        Comando.Execute
        '*************************************************************************************************************************
        '****************************************************************************************************************************
    Arquivo.Close
    Main
    '****************************************************************************************************************************
     Dim SQL_PB   As String
    SQL_PB = CaminhoSistemaTerceiros + ".APURACAO_AJUSTE_ST"
    '****************************************************************************************************************************
    Set Parametro0 = Comando.CreateParameter("ParperIni", adDate, adParamInput)
    Set Parametro1 = Comando.CreateParameter("ParperFim", adDate, adParamInput)
    Set Parametro2 = Comando.CreateParameter("ParEmpresa", adVarChar, adParamInput, 256)
     With Comando
        .ActiveConnection = Arquivo
        .CommandText = SQL_PB
        .Parameters.Append Parametro0
        .Parameters.Append Parametro1
        .Parameters.Append Parametro2
        .Parameters(0).Value = CDate(MDataPri(TblWorkEmp("Data")))
        .Parameters(1).Value = CDate(MDataUlt(TblWorkEmp("Data")))
        .Parameters(2).Value = Loja
        .CommandType = adCmdStoredProc
        .Execute
    End With
    '****************************************************************************************************************************
    Arquivo.Close
    Main
        
        Screen.MousePointer = 0
        '*************************************************************************************************************************
        MsgBox "Gerado com Sucesso !!!", vbInformation, "Atenção !!!"
        '*************************************************************************************************************************
     End If
     Me.Visible = True
End Sub
'*********************************************************************************************************************************
Private Sub CmdSped_Click()
    FraSped.Visible = True
    If EmpresaUF <> "GO" Then CmdItem(6).Visible = False
    CmdP9.Visible = False
    CmdItem(0).SetFocus
End Sub
Private Sub CmdSpedE115_Click()
    Fra_E115.Visible = True
    CmdE115(0).SetFocus
End Sub
Private Sub CmdFiltrar_Click()
    If PLstCount(ListaEmpresa) = 0 Then
        MsgBox UCase("Selecione pelo menos uma Empresa"), vbCritical, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    RelRo = False
   'If EmpresaUF = "RO" Then
   '    Msg = MsgBox("Esta apuraração é apenas para Incluir" + Chr(13) + "Energia Elétrica nos Relatórios ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
   '    If Msg = vbYes Then
   '       RelRo = True
   '    End If
   'End If
    '****************************************************************************************************************************

    
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    CmdSped.Enabled = False
    CmdSpedE115.Enabled = False
    CmdFiltrar.Enabled = False
    CmdImpOk.Enabled = False
    CmdP9.Enabled = False
    CmdImpCancel.Enabled = False
    RemoveMenus
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Empresa = TblWorkEmp("Empresa")
    '****************************************************************************************************************************
    Me.Caption = "LIMPANDO TABELAS ...": DoEvents
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DROP TABLE  T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = " CREATE TABLE T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA    VARCHAR2(2),"
    SQL = SQL + " UltPagina  NUMBER(5))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " (EMPRESA,UltPagina)"
    SQL = SQL + " VALUES ("
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ","
    SQL = SQL + MSqlStr(Val(TxtUltPagina) - 1) + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "VERIFICANDO SALDO CREDOR DO MÊS ANTERIOR ...": DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT SaldoCredor FROM LivSaldoApu " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND MesAno = " + MSqlStr(MDataAnt(TblWorkEmp("Data")))
    Set TblConsSaldoCredorAnt = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsSaldoCredorAnt.EOF) Then
        TxtSaldoCredorAnt = MFormat(TblConsSaldoCredorAnt("SaldoCredor"), "999999999999#,##")
    End If
    '****************************************************************************************************************************
    Me.Caption = "TOTALIZANDO REGISTROS DE PEDIDOS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*)  " + Chr(13)
    SQL = SQL + " FROM ( " + Chr(13)
    SQL = SQL + " SELECT VendaPedido.Registro " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " VendaPedido," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais," + Chr(13)
    SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
    SQL = SQL + " Cep," + Chr(13)
    SQL = SQL + " CadTipoMovimento " + Chr(13)
    SQL = SQL + " WHERE VendaPedido.Registro = VendaPedidoFiscais.Registro " + Chr(13)
    SQL = SQL + " AND    Destinatario.Cep = Cep.Codigo " + Chr(13)
    SQL = SQL + " AND    Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
    SQL = SQL + " AND    VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "VendaPedido.Empresa") + Chr(13)
    SQL = SQL + " AND    VendaPedido.DataPedido BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + " AND    VendaPedido.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + " AND    VendaPedidoFiscais.Cfop >= " + MSqlStr("5000") + Chr(13)
    SQL = SQL + " AND    CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
    SQL = SQL + " AND    CadTipoMovimento.LivrosIcMs = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND    VendaPedido.SituacaoDocFiscal NOT IN ('02', '04', '05')" + Chr(13)
    SQL = SQL + " UNION" + Chr(13)
    SQL = SQL + " SELECT Registro" + Chr(13)
    SQL = SQL + " FROM LivCte" + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    SQL = SQL + " AND    Emissao BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + " ) A"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = TblCons(0) + 1
    '****************************************************************************************************************************
    Me.Caption = "CRIANDO TEMPORARIOS ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DELETE LivSaida "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE LivSaidaApu WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND DataEmissao " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data")))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DROP TABLE T" + UsuarioCodigo + "_LivSaidaApuTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "CREATE TABLE T" + UsuarioCodigo + "_LivSaidaApuTmp  AS SELECT * FROM LivSaida WHERE 1=2"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = "DELETE LivEntrada"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE LivEntradaApu WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND DataEntrada " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data")))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE T" + UsuarioCodigo + "_LivEntradaApuTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE T" + UsuarioCodigo + "_LivEntradaApuTmp  AS SELECT * FROM LivEntrada WHERE 1=2"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "ANALISANDO FATURAMENTO ...": DoEvents
    '****************************************************************************************************************************
    Dim TblConsVendaPedido As Recordset
    '****************************************************************************************************************************
    SQL = " SELECT * FROM (" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " VendaPedido.Registro," + Chr(13)
    SQL = SQL + " VendaPedido.UsuarioCadastro," + Chr(13)
    SQL = SQL + " VendaPedido.RegFiscal," + Chr(13)
    SQL = SQL + " VendaPedido.DataPedido," + Chr(13)
    SQL = SQL + " VendaPedido.Nota," + Chr(13)
    SQL = SQL + " VendaPedido.Serie," + Chr(13)
    SQL = SQL + " VendaPedido.Destinatario," + Chr(13)
    SQL = SQL + " VendaPedido.ValorContabil," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.Cfop," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.TipoMovimento," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.Decreto," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IcmsBase + VendaPedidoFiscais.IcmsIsento + VendaPedidoFiscais.IcmsOutras  + VendaPedidoFiscais.IpiCredito AS Contabil " + " ," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IcmsBase," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IcmsImposto," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.Aliquota," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IcmsIsento," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IcmsOutras," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IcmsSt," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IpiBase," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IpiImposto," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IpiCredito," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IpiIsento, " + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IpiOutras, " + Chr(13)
    SQL = SQL + " LPAD(Cep.UF,2) AS UF, " + Chr(13)
    SQL = SQL + " Destinatario.IeRg AS IeRg,  " + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.Cst, " + Chr(13)
    SQL = SQL + " (SELECT NVL(SUM(ValorIcmsDiferido),0) FROM VendaPedidoItem WHERE Registro = VendaPedidoFiscais.Registro And Cfop = VendaPedidoFiscais.Cfop And Cst = VendaPedidoFiscais.Cst And Icms = VendaPedidoFiscais.Aliquota) As Diferimento" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaPedido," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais," + Chr(13)
    SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
    SQL = SQL + " Cep," + Chr(13)
    SQL = SQL + " CadTipoMovimento " + Chr(13)
    SQL = SQL + " WHERE VendaPedido.Registro = VendaPedidoFiscais.Registro " + Chr(13)
    SQL = SQL + " AND   Destinatario.Cep = Cep.Codigo " + Chr(13)
    SQL = SQL + " AND   Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
    SQL = SQL + " AND   VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "VendaPedido.Empresa") + Chr(13)
    SQL = SQL + " AND   VendaPedido.DataPedido BETWEEN " + DatMinSql + " AND " + DatMaxSql
    SQL = SQL + " AND   VendaPedido.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   VendaPedidoFiscais.Cfop >= " + MSqlStr("5000") + Chr(13)
    SQL = SQL + " AND   VendaPedido.SituacaoDocFiscal NOT IN ('02', '04', '05')" + Chr(13)
    SQL = SQL + " AND   CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
    SQL = SQL + " AND   CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " UNION" + Chr(13)
    SQL = SQL + " SELECT L.Registro," + Chr(13)
    SQL = SQL + MSqlStr(UsuarioOracle) + "," + Chr(13)
    SQL = SQL + "  L.Registro," + Chr(13)
    SQL = SQL + "  L.Emissao," + Chr(13)
    SQL = SQL + "  L.Documento," + Chr(13)
    SQL = SQL + "  L.Serie," + Chr(13)
    SQL = SQL + " '00000-0'," + Chr(13)
    SQL = SQL + "  L.Total," + Chr(13)
    SQL = SQL + "  L.Cfop," + Chr(13)
    SQL = SQL + " '000'," + Chr(13)
    SQL = SQL + " '0000'," + Chr(13)
    SQL = SQL + "  L.Total," + Chr(13)
    SQL = SQL + "  L.BaseIcms," + Chr(13)
    SQL = SQL + "  L.ValorIcms," + Chr(13)
    SQL = SQL + "  L.AliquotaIcms," + Chr(13)
    SQL = SQL + " 0," + Chr(13)
    SQL = SQL + " 0," + Chr(13)
    SQL = SQL + " 0," + Chr(13)
    SQL = SQL + " 0," + Chr(13)
    SQL = SQL + " 0," + Chr(13)
    SQL = SQL + " 0," + Chr(13)
    SQL = SQL + " 0," + Chr(13)
    SQL = SQL + " 0," + Chr(13)
    SQL = SQL + " C.Uf," + Chr(13)
    SQL = SQL + " 'ISENTO'," + Chr(13)
    SQL = SQL + " L.CstIcms, " + Chr(13)
    SQL = SQL + " 0 " + Chr(13)
    SQL = SQL + " FROM   LivCte  L," + Chr(13)
    SQL = SQL + " " + TabelaDestinatario + " D," + Chr(13)
    SQL = SQL + " CEP C" + Chr(13)
    SQL = SQL + " WHERE  L.Participante = D.Codigo" + Chr(13)
    SQL = SQL + " AND    D.Cep = C.Codigo" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "L.Empresa") + Chr(13)
    SQL = SQL + " AND    L.Emissao BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + " AND    L.Situacao IN ('00','06')" + Chr(13)
    SQL = SQL + "               ) A" + Chr(13)
    SQL = SQL + " ORDER BY DataPedido, Registro " + Chr(13)
    Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsVendaPedido.EOF) Then
        TblConsVendaPedido.MoveFirst
        Ac = ""
        '************************************************************************************************************************
        While Not (TblConsVendaPedido.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            VrIcmsSt = 0
            '********************************************************************************************************************
            If Mid(TblConsVendaPedido("Cfop"), 2, 3) <> "929" Then
                If Ac <> TblConsVendaPedido("Registro") Then
                    Ac = TblConsVendaPedido("Registro")
                    SQL = " SELECT IcmsSt  " + Chr(13)
                    SQL = SQL + " FROM VendaPedido" + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(Ac)
                    Set TblConsVendaPedidoSt = AbreTabela.SqlSELECT(SQL)
                    VrIcmsSt = MVal(TblConsVendaPedidoSt("IcmsSt"))
                    Set TblConsVendaPedidoSt = Nothing
                End If
                SQL = "INSERT INTO T" + UsuarioCodigo + "_LivSaidaApuTmp (" + Chr(13)
                SQL = SQL + " Registro, " + Chr(13)
                SQL = SQL + " Empresa, " + Chr(13)
                SQL = SQL + " Usuario, " + Chr(13)
                SQL = SQL + " RegFiscal, " + Chr(13)
                SQL = SQL + " DataEmissao, " + Chr(13)
                SQL = SQL + " Especie, " + Chr(13)
                SQL = SQL + " NumeracaoInicial, " + Chr(13)
                SQL = SQL + " NumeracaoFinal, " + Chr(13)
                SQL = SQL + " Serie, " + Chr(13)
                SQL = SQL + " SubSerie, " + Chr(13)
                SQL = SQL + " Destinatario, " + Chr(13)
                SQL = SQL + " TipoMovimento, " + Chr(13)
                SQL = SQL + " Decreto, " + Chr(13)
                SQL = SQL + " NaturezaDip, " + Chr(13)
                SQL = SQL + " Cfop, " + Chr(13)
                SQL = SQL + " Ciopi, " + Chr(13)
                SQL = SQL + " Referencia, " + Chr(13)
                SQL = SQL + " UF, " + Chr(13)
                SQL = SQL + " ValorContabil, " + Chr(13)
                SQL = SQL + " BaseCalculoIcms, " + Chr(13)
                SQL = SQL + " ValorContabilNC, " + Chr(13)
                SQL = SQL + " BaseCalculoIcmsNC, " + Chr(13)
                SQL = SQL + " AliquotaIcms, " + Chr(13)
                SQL = SQL + " ImpostoIcms, " + Chr(13)
                SQL = SQL + " IsentasIcms, " + Chr(13)
                SQL = SQL + " OutrasIcms, " + Chr(13)
                SQL = SQL + " IcmsST, " + Chr(13)
                SQL = SQL + " VrIcmsSt, " + Chr(13)
                SQL = SQL + " Complemento, " + Chr(13)
                SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                SQL = SQL + " AliquotaIpi, " + Chr(13)
                SQL = SQL + " ImpostoIpi, " + Chr(13)
                SQL = SQL + " IsentasIpi, " + Chr(13)
                SQL = SQL + " OutrasIpi, " + Chr(13)
                SQL = SQL + " Observacao) " + Chr(13)
                SQL = SQL + " VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblConsVendaPedido("Registro")) + ", " + Chr(13)                   'Registro
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                            'Empresa
                SQL = SQL + MSqlStr(TblConsVendaPedido("UsuarioCadastro")) + ", " + Chr(13)            'Usuario
                SQL = SQL + MSqlStr(TblConsVendaPedido("RegFiscal")) + ", " + Chr(13)                  'RegFiscal
                MascTip = "##/##/####": MascCpo = TblConsVendaPedido("DataPedido"): Mascara
                SQL = SQL + MascRetSql + ", " + Chr(13)                                                'DataEmissao

                If TblConsVendaPedido("Serie") <> "CT" Then
                   SQL = SQL + MSqlStr("NF") + ", " + Chr(13)                                          'Especie
                Else
                   SQL = SQL + MSqlStr("CT") + ", " + Chr(13)                                          'Especie
                End If
                SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoInicial
                SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoFinal
                If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                    If TblConsVendaPedido("Serie") <> "CT" Then
                       SQL = SQL + MSqlStr(TblConsVendaPedido("Serie")) + ", " + Chr(13)               'Serie
                    Else
                       SQL = SQL + MSqlStr("UN") + ", " + Chr(13)                                      'Serie
                    End If
                Else
                    SQL = SQL + MSqlStr("1") + ", " + Chr(13)                                          'Serie
                End If

                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'SubSerie
                SQL = SQL + MSqlStr(TblConsVendaPedido("Destinatario")) + ", " + Chr(13)               'Destinatario
                SQL = SQL + MSqlStr(TblConsVendaPedido("TipoMovimento")) + ", " + Chr(13)              'TipoMovimento
                SQL = SQL + MSqlStr(TblConsVendaPedido("Decreto")) + ", " + Chr(13)                    'Decreto
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'NaturezaDip
                SQL = SQL + MSqlStr(TblConsVendaPedido("Cfop")) + ", " + Chr(13)                       'Cfop
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Ciopi
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Referencia
                SQL = SQL + MSqlStr(TblConsVendaPedido("UF")) + ", " + Chr(13)                         'UF
                'If Right(TblConsVendaPedido("Cst"), 2) = "51" And TblConsVendaPedido("Diferimento") > 0 Then
                '    vContabil = TblConsVendaPedido("Contabil") + TblConsVendaPedido("IcmsSt") - TblConsVendaPedido("Diferimento")
                'Else
                    vContabil = TblConsVendaPedido("Contabil") + TblConsVendaPedido("IcmsSt")          'ValorContabil
                'End If
                SQL = SQL + MSqlNum(vContabil) + ", " + Chr(13)
                SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsBase")) + ", " + Chr(13)                   'BaseCalculoIcms
                If TblConsVendaPedido("IeRg") = "ISENTO" Then
                    SQL = SQL + MSqlNum(TblConsVendaPedido("Contabil") + VrIcmsSt) + ", " + Chr(13)    'ValorContabilNC
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsBase")) + ", " + Chr(13)               'BaseCalculoIcmsNC
                Else
                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                          'ValorContabilNC
                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                          'BaseCalculoIcmsNC
                End If
                SQL = SQL + MSqlNum(TblConsVendaPedido("Aliquota")) + ", " + Chr(13)                   'AliquotaIcms
                SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsImposto")) + ", " + Chr(13)                'ImpostoIcms
                SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsIsento")) + ", " + Chr(13)                 'IsentasIcms
                SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsOutras")) + ", " + Chr(13)                 'OutrasIcms
                SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsSt")) + ", " + Chr(13)                     'IcmsST
                SQL = SQL + MSqlNum(VrIcmsSt) + ", " + Chr(13)                                         'VrIcmsSt
                COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaPedido("IpiCredito"))
                SQL = SQL + MSqlNum(COMPLEMENTO) + ", " + Chr(13)                                      'Complemento
                SQL = SQL + MSqlNum(TblConsVendaPedido("IpiBase")) + ", " + Chr(13)                    'BaseCalculoIpi
                If TblConsVendaPedido("IpiBase") <> 0 Then
                    AliquotaIpi = TblConsVendaPedido("IpiCredito") / TblConsVendaPedido("IpiBase") * 100
                Else
                    AliquotaIpi = 0
                End If
                SQL = SQL + MSqlNum(AliquotaIpi) + ", " + Chr(13)                                      'AliquotaIpi
                SQL = SQL + MSqlNum(TblConsVendaPedido("IpiImposto")) + ", " + Chr(13)                 'ImpostoIpi
                SQL = SQL + MSqlNum(TblConsVendaPedido("IpiIsento")) + ", " + Chr(13)                  'IsentasIpi
                SQL = SQL + MSqlNum(TblConsVendaPedido("IpiOutras")) + ", " + Chr(13)                  'OutrasIpi
                SQL = SQL + MSqlStr(" ") + ") "                                                        'Observacao
                AbreTabela.SqlSELECT (SQL)
                AbreTabela.SqlSELECT (Replace(UCase(SQL), UCase("T" + UsuarioCodigo + "_LivSaidaApuTmp"), "LivSaidaApu"))
            Else
                SQL = "INSERT INTO T" + UsuarioCodigo + "_LivSaidaApuTmp (" + Chr(13)
                SQL = SQL + " Registro, " + Chr(13)
                SQL = SQL + " Empresa, " + Chr(13)
                SQL = SQL + " Usuario, " + Chr(13)
                SQL = SQL + " RegFiscal, " + Chr(13)
                SQL = SQL + " DataEmissao, " + Chr(13)
                SQL = SQL + " Especie, " + Chr(13)
                SQL = SQL + " NumeracaoInicial, " + Chr(13)
                SQL = SQL + " NumeracaoFinal, " + Chr(13)
                SQL = SQL + " Serie, " + Chr(13)
                SQL = SQL + " SubSerie, " + Chr(13)
                SQL = SQL + " Destinatario, " + Chr(13)
                SQL = SQL + " TipoMovimento, " + Chr(13)
                SQL = SQL + " Decreto, " + Chr(13)
                SQL = SQL + " NaturezaDip, " + Chr(13)
                SQL = SQL + " Cfop, " + Chr(13)
                SQL = SQL + " Ciopi, " + Chr(13)
                SQL = SQL + " Referencia, " + Chr(13)
                SQL = SQL + " UF, " + Chr(13)
                SQL = SQL + " ValorContabil, " + Chr(13)
                SQL = SQL + " BaseCalculoIcms, " + Chr(13)
                SQL = SQL + " ValorContabilNc, " + Chr(13)
                SQL = SQL + " BaseCalculoIcmsNc, " + Chr(13)
                SQL = SQL + " AliquotaIcms, " + Chr(13)
                SQL = SQL + " ImpostoIcms, " + Chr(13)
                SQL = SQL + " IsentasIcms, " + Chr(13)
                SQL = SQL + " OutrasIcms, " + Chr(13)
                SQL = SQL + " IcmsST, " + Chr(13)
                SQL = SQL + " VrIcmsSt, " + Chr(13)
                SQL = SQL + " Complemento, " + Chr(13)
                SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                SQL = SQL + " AliquotaIpi, " + Chr(13)
                SQL = SQL + " ImpostoIpi, " + Chr(13)
                SQL = SQL + " IsentasIpi, " + Chr(13)
                SQL = SQL + " OutrasIpi, " + Chr(13)
                SQL = SQL + " Observacao) " + Chr(13)
                SQL = SQL + " VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblConsVendaPedido("Registro")) + ", " + Chr(13)                   'Registro
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                            'Empresa
                SQL = SQL + MSqlStr(TblConsVendaPedido("UsuarioCadastro")) + ", " + Chr(13)            'Usuario
                SQL = SQL + MSqlStr(TblConsVendaPedido("RegFiscal")) + ", " + Chr(13)                  'RegFiscal
                MascTip = "##/##/####": MascCpo = TblConsVendaPedido("DataPedido"): Mascara
                SQL = SQL + MascRetSql + ", " + Chr(13)                                                'DataEmissao

                If TblConsVendaPedido("Serie") <> "CT" Then
                   SQL = SQL + MSqlStr("NF") + ", " + Chr(13)                                          'Especie
                Else
                   SQL = SQL + MSqlStr("CT") + ", " + Chr(13)                                          'Especie
                End If
                SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoInicial
                SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoFinal
                If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                    If TblConsVendaPedido("Serie") <> "CT" Then
                       SQL = SQL + MSqlStr(TblConsVendaPedido("Serie")) + ", " + Chr(13)               'Serie
                    Else
                       SQL = SQL + MSqlStr("UN") + ", " + Chr(13)                                      'Serie
                    End If
                Else
                    SQL = SQL + MSqlStr("1") + ", " + Chr(13)                                          'Serie
                End If

                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'SubSerie
                SQL = SQL + MSqlStr(TblConsVendaPedido("Destinatario")) + ", " + Chr(13)               'Destinatario
                SQL = SQL + MSqlStr(TblConsVendaPedido("TipoMovimento")) + ", " + Chr(13)              'TipoMovimento
                SQL = SQL + MSqlStr(TblConsVendaPedido("Decreto")) + ", " + Chr(13)                    'Decreto
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'NaturezaDip
                SQL = SQL + MSqlStr(Left(TblConsVendaPedido("Cfop"), 1) + "929") + ", " + Chr(13)      'Cfop
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Ciopi
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Referencia
                SQL = SQL + MSqlStr(TblConsVendaPedido("UF")) + ", " + Chr(13)                         'UF
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'ValorContabil
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'BaseCalculoIcms
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'ValorContabilNC
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'BaseCalculoIcmsNC
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'AliquotaIcms
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'ImpostoIcms
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'IsentasIcms
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'OutrasIcms
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'IcmsST
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'VrIcmsSt
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'Complemento
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'BaseCalculoIpi
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'AliquotaIpi
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'ImpostoIpi
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'IsentasIpi
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'OutrasIpi
                SQL = SQL + MSqlStr(" ") + ") "                                                        'Observacao
                AbreTabela.SqlSELECT (SQL)
                AbreTabela.SqlSELECT (Replace(UCase(SQL), UCase("T" + UsuarioCodigo + "_LivSaidaApuTmp"), "LivSaidaApu"))
            End If
            Set TblConsVendaPedidoFiscais = Nothing
            TblConsVendaPedido.MoveNext
        Wend
    End If
    Set TblConsVendaPedido = Nothing
    '****************************************************************************************************************************
    Me.Caption = "ANALISANDO ECFS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT Count(*)  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcf " + Chr(13)
    SQL = SQL + " WHERE CanceladoOk IS NULL" + Chr(13)
    SQL = SQL + " AND   GerencialOk IS NULL" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + DatMinSql + " AND " + DatMaxSql
    SQL = SQL + " AND   Registro IN (SELECT Registro FROM VendaEcfFiscais)"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = TblCons(0) + 1
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT *  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcf " + Chr(13)
    SQL = SQL + " WHERE CanceladoOk IS NULL" + Chr(13)
    SQL = SQL + " AND   GerencialOk IS NULL" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + " AND   Registro IN (SELECT Registro FROM VendaEcfFiscais)" + Chr(13)
   'SQL = SQL + " AND   Registro ='QUICKACESS'"
    SQL = SQL + " ORDER BY Data, Registro " + Chr(13)
    Set TblConsVendaEcf = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsVendaEcf.EOF) Then
        TblConsVendaEcf.MoveFirst
        '************************************************************************************************************************
        While Not (TblConsVendaEcf.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " Aliquota , " + Chr(13)
            SQL = SQL + " IcmsBase + IcmsIsento + IcmsOutras  + IpiCredito AS Contabil " + " ," + Chr(13)
            SQL = SQL + " IcmsBase , " + Chr(13)
            SQL = SQL + " IcmsImposto , " + Chr(13)
            SQL = SQL + " IcmsSt , " + Chr(13)
            SQL = SQL + " IcmsIsento , " + Chr(13)
            SQL = SQL + " IcmsOutras , " + Chr(13)
            SQL = SQL + " IpiBase , " + Chr(13)
            SQL = SQL + " IpiImposto , " + Chr(13)
            SQL = SQL + " IpiIsento , " + Chr(13)
            SQL = SQL + " IpiOutras , " + Chr(13)
            SQL = SQL + " IpiCredito , " + Chr(13)
            SQL = SQL + " TipoMovimento , " + Chr(13)
            SQL = SQL + " Decreto , " + Chr(13)
            SQL = SQL + " Cfop   " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " VendaEcfFiscais " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Registro = " + MSqlStr(TblConsVendaEcf("Registro")) + Chr(13)
            Set TblConsVendaEcfFiscais = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsVendaEcfFiscais.EOF) Then
                TblConsVendaEcfFiscais.MoveFirst
                While Not (TblConsVendaEcfFiscais.EOF)
                    If Val(TblConsVendaEcfFiscais("Cfop")) >= 5000 Then
                        '********************************************************************************************************
                        SQL = ""
                        SQL = " SELECT Cfop ,LivrosIcms , LivrosIpi FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TblConsVendaEcfFiscais("TipoMovimento"))
                        Set TblConsTipoMov = AbreTabela.SqlSELECT(SQL)
                        Ok = True
                        If IsNull(TblConsTipoMov("Cfop")) Then Ok = False
                        If Not (IsNull(TblConsTipoMov("Cfop"))) Then
                            If Left(TblConsTipoMov("Cfop"), 1) <> "S" Then Ok = False
                        End If
                        If IsNull(TblConsTipoMov("LivrosIcms")) Then Ok = False
                        '********************************************************************************************************
                        If Ok = True Then
                            SQL = "INSERT INTO T" + UsuarioCodigo + "_LivSaidaApuTmp (" + Chr(13)
                            SQL = SQL + " Registro, " + Chr(13)
                            SQL = SQL + " Empresa, " + Chr(13)
                            SQL = SQL + " Usuario, " + Chr(13)
                            SQL = SQL + " RegFiscal, " + Chr(13)
                            SQL = SQL + " DataEmissao, " + Chr(13)
                            SQL = SQL + " Especie, " + Chr(13)
                            SQL = SQL + " NumeracaoInicial, " + Chr(13)
                            SQL = SQL + " NumeracaoFinal, " + Chr(13)
                            SQL = SQL + " Serie, " + Chr(13)
                            SQL = SQL + " SubSerie, " + Chr(13)
                            SQL = SQL + " Destinatario, " + Chr(13)
                            SQL = SQL + " TipoMovimento, " + Chr(13)
                            SQL = SQL + " Decreto, " + Chr(13)
                            SQL = SQL + " NaturezaDip, " + Chr(13)
                            SQL = SQL + " Cfop, " + Chr(13)
                            SQL = SQL + " Ciopi, " + Chr(13)
                            SQL = SQL + " Referencia, " + Chr(13)
                            SQL = SQL + " UF, " + Chr(13)
                            SQL = SQL + " ValorContabil, " + Chr(13)
                            SQL = SQL + " BaseCalculoIcms, " + Chr(13)
                            SQL = SQL + " ValorContabilNC, " + Chr(13)
                            SQL = SQL + " BaseCalculoIcmsNC, " + Chr(13)
                            SQL = SQL + " AliquotaIcms, " + Chr(13)
                            SQL = SQL + " ImpostoIcms, " + Chr(13)
                            SQL = SQL + " IsentasIcms, " + Chr(13)
                            SQL = SQL + " OutrasIcms, " + Chr(13)
                            SQL = SQL + " IcmsST, " + Chr(13)
                            SQL = SQL + " VrIcmsSt, " + Chr(13)
                            SQL = SQL + " Complemento, " + Chr(13)
                            SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                            SQL = SQL + " AliquotaIpi, " + Chr(13)
                            SQL = SQL + " ImpostoIpi, " + Chr(13)
                            SQL = SQL + " IsentasIpi, " + Chr(13)
                            SQL = SQL + " OutrasIpi, " + Chr(13)
                            SQL = SQL + " Observacao) " + Chr(13)
                            SQL = SQL + " VALUES ( " + Chr(13)
                            SQL = SQL + MSqlStr(TblConsVendaEcf("Registro")) + ", " + Chr(13)                   'Registro
                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                         'Empresa
                            SQL = SQL + MSqlStr(TblConsVendaEcf("UsuarioCadastro")) + ", " + Chr(13)            'Usuario
                            SQL = SQL + MSqlStr(TblConsVendaEcf("RegFiscal")) + ", " + Chr(13)                  'RegFiscal
                            MascTip = "##/##/####": MascCpo = TblConsVendaEcf("Data"): Mascara
                            SQL = SQL + MascRetSql + ", " + Chr(13)                                             'DataEmissao
                            SQL = SQL + MSqlStr("MR") + ", " + Chr(13)                                          'Especie
                            SQL = SQL + MSqlStr(TblConsVendaEcf("Inicial")) + ", " + Chr(13)                    'NumeracaoInicial
                            SQL = SQL + MSqlStr(TblConsVendaEcf("Final")) + ", " + Chr(13)                      'NumeracaoFinal
                            SQL = SQL + MSqlStr(TblConsVendaEcf("Ecf")) + ", " + Chr(13)                        'Serie
                            SQL = SQL + MSqlStr(TblConsVendaEcf("Ecf")) + ", " + Chr(13)                        'SubSerie
                            SQL = SQL + MSqlStr(Destinatario) + ", " + Chr(13)                                  'Destinatario
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("TipoMovimento")) + ", " + Chr(13)       'TipoMovimento
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Decreto")) + ", " + Chr(13)             'Decreto
                            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                          'NaturezaDip
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Cfop")) + ", " + Chr(13)                'Cfop
                            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                          'Ciopi
                            Ref = ""
                            SQL = SQL + MSqlStr(Ref) + ", " + Chr(13)                                           'Referencia
                            SQL = SQL + MSqlStr(UF) + ", " + Chr(13)                                            'UF
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Contabil")) + ", " + Chr(13)            'ValorContabil
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsBase")) + ", " + Chr(13)            'BaseCalculoIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Contabil")) + ", " + Chr(13)            'ValorContabilNC
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsBase")) + ", " + Chr(13)            'BaseCalculoIcmsNC
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Aliquota")) + ", " + Chr(13)            'AliquotaIcms
                            Imposto = MVal(TblConsVendaEcfFiscais("IcmsImposto"))
                            SQL = SQL + MSqlNum(Imposto) + ", " + Chr(13)                                       'ImpostoIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsIsento")) + ", " + Chr(13)          'IsentasIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsOutras")) + ", " + Chr(13)          'OutrasIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsSt")) + ", " + Chr(13)              'IcmsST
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'VrIcmsSt
                            COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaEcfFiscais("IcmsOutras"))
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'Complemento
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'BaseCalculoIpi
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'AliquotaIpi
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'ImpostoIpi
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'IsentasIpi
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'OutrasIpi
                            SQL = SQL + MSqlStr(" ") + ") "                                                     'Observacao
                            AbreTabela.SqlSELECT (SQL)
                            AbreTabela.SqlSELECT (Replace(UCase(SQL), UCase("T" + UsuarioCodigo + "_LivSaidaApuTmp"), "LivSaidaApu"))
                          End If
                    End If
                    TblConsVendaEcfFiscais.MoveNext
                Wend
            End If
            Set TblConsVendaEcfFiscais = Nothing
            TblConsVendaEcf.MoveNext
        Wend
    End If
    Set TblConsVendaEcf = Nothing
    Termometro.Value = Termometro.Max
    '****************************************************************************************************************************
    Me.Caption = "ANALISANDO GEMS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT Count(*)  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "     EstGems," + Chr(13)
    SQL = SQL + "     EstGemsFiscais," + Chr(13)
    SQL = SQL + "     CadFornecedor," + Chr(13)
    SQL = SQL + "     Cep," + Chr(13)
    SQL = SQL + "     CadTipoMovimento," + Chr(13)
    SQL = SQL + "     CobDocTipo" + Chr(13)
    SQL = SQL + " WHERE CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
    SQL = SQL + " AND   CadFornecedor.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "EstGems.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "EstGems.EmpresaEntrada") + Chr(13)
    SQL = SQL + " AND   EstGems.Data BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + " AND   EstGems.Registro = EstGemsFiscais.Registro" + Chr(13)
    SQL = SQL + " AND   Estgems.DocumentoEspecie = CobDocTipo.Codigo" + Chr(13)
    SQL = SQL + " AND   CobDocTipo.Fiscal = 'X'" + Chr(13)
    SQL = SQL + " AND   EstGems.Cfop <> " + MSqlStr("9999") + Chr(13)
    SQL = SQL + " AND   EstGems.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms =" + MSqlStr("X") + " )"
    SQL = SQL + " AND   EstGemsFiscais.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
    SQL = SQL + " AND   EstGemsFiscais.Cfop < " + MSqlStr("5000") + Chr(13)
    SQL = SQL + " AND   CadTipoMovimento.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
    If EmpresaUF = "RO" And RelRo = False Then
       SQL = SQL + " AND   CobDocTipo.ModeloFiscal NOT IN ('06', '66') " + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = TblCons(0) + 1
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = " SELECT * FROM (" + Chr(13)
    SQL = SQL + "     SELECT EstGems.Registro," + Chr(13)
    SQL = SQL + "     EstGems.Empresa," + Chr(13)
    SQL = SQL + "     EstGems.PautaFiscal," + Chr(13)
    SQL = SQL + "     EstGems.ValorContabil AS ValorContabilGems," + Chr(13)
    SQL = SQL + "     Estgems.SituacaoDocFiscal," + Chr(13)
    SQL = SQL + "     EstGems.BaseIcms," + Chr(13)
    SQL = SQL + "     EstGems.Icms," + Chr(13)
    SQL = SQL + "     EstGems.UsuarioCadastro," + Chr(13)
    SQL = SQL + "     EstGems.RegFiscal," + Chr(13)
    SQL = SQL + "     EstGems.Data," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoData," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoEspecie," + Chr(13)
    SQL = SQL + "     EstGems.Documento," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoSerie," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoEmitente," + Chr(13)
    SQL = SQL + "     Cep.UF AS UF," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.Aliquota ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.AliquotaSimples ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsBase+EstGemsFiscais.IcmsBaseSimples+EstGemsFiscais.IcmsIsento+EstGemsFiscais.IcmsOutras+EstGemsFiscais.IcmsSt+EstGemsFiscais.IpiCredito AS Contabil," + Chr(13)
    'Processo - 258373 QUICKACESS
    SQL = SQL + "     EstGemsFiscais.IcmsBase+EstGemsFiscais.IcmsBaseSimples AS IcmsBase," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsBaseSimples," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsImposto+EstGemsFiscais.IcmsImpostoSimples AS IcmsImposto," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsImpostoSimples," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsSt," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.ValorIcmsDifal," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsIsento ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsOutras ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiBase ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiImposto ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiIsento ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiOutras ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiCredito ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.TipoMovimento ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.Decreto ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.Cfop," + Chr(13)
    'processo 250762
    SQL = SQL + "     EstGemsFiscais.Fecp," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.FecpSt" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "     EstGems," + Chr(13)
    SQL = SQL + "     EstGemsFiscais," + Chr(13)
    SQL = SQL + "     CadFornecedor," + Chr(13)
    SQL = SQL + "     Cep," + Chr(13)
    SQL = SQL + "     CadTipoMovimento," + Chr(13)
    SQL = SQL + "     CobDocTipo" + Chr(13)
    SQL = SQL + " WHERE CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
    SQL = SQL + " AND   CadFornecedor.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "EstGems.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "EstGems.EmpresaEntrada") + Chr(13)
    SQL = SQL + " AND   EstGems.Data BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + " AND   EstGems.Registro = EstGemsFiscais.Registro" + Chr(13)
    SQL = SQL + " AND   Estgems.DocumentoEspecie = CobDocTipo.Codigo" + Chr(13)
    SQL = SQL + " AND   CobDocTipo.Fiscal = 'X'" + Chr(13)
    SQL = SQL + " AND   EstGems.Cfop <> " + MSqlStr("9999") + Chr(13)
    SQL = SQL + " AND   EstGems.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms =" + MSqlStr("X") + " )" + Chr(13)
    SQL = SQL + " AND   EstGemsFiscais.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
    SQL = SQL + " AND   EstGemsFiscais.Cfop < " + MSqlStr("5000") + Chr(13)
    SQL = SQL + " AND   EstGemsFiscais.Cfop <> " + MSqlStr("9999") + Chr(13)
    SQL = SQL + " AND   CadTipoMovimento.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
    If EmpresaUF = "RO" And RelRo = False Then
       SQL = SQL + " AND   CobDocTipo.ModeloFiscal NOT IN ('06', '66') " + Chr(13)
    End If
    SQL = SQL + "               ) A" + Chr(13)
    SQL = SQL + " ORDER BY Data, Registro" + Chr(13)
    Set TblConsEstgems = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsEstgems.EOF) Then
    TblConsEstgems.MoveFirst
    '****************************************************************************************************************************
        While Not (TblConsEstgems.EOF)
            '************************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '************************************************************************************************************************
            Me.Caption = "Analisando GEMS : " + TblConsEstgems("Registro") + " ..."
            SQL = "INSERT INTO T" + UsuarioCodigo + "_LivEntradaApuTmp (" + Chr(13)
            SQL = SQL + " Registro, " + Chr(13)
            SQL = SQL + " Empresa, " + Chr(13)
            SQL = SQL + " Usuario, " + Chr(13)
            SQL = SQL + " RegFiscal, " + Chr(13)
            SQL = SQL + " DataEntrada, " + Chr(13)
            SQL = SQL + " DataEmissao, " + Chr(13)
            SQL = SQL + " Especie, " + Chr(13)
            SQL = SQL + " Numeracao, " + Chr(13)
            SQL = SQL + " Serie, " + Chr(13)
            SQL = SQL + " Fornecedor, " + Chr(13)
            SQL = SQL + " TipoMovimento, " + Chr(13)
            SQL = SQL + " Decreto, " + Chr(13)
            SQL = SQL + " NaturezaDip, " + Chr(13)
            SQL = SQL + " Cfop, " + Chr(13)
            SQL = SQL + " Ciopi, " + Chr(13)
            SQL = SQL + " Referencia, " + Chr(13)
            SQL = SQL + " UF, " + Chr(13)
            SQL = SQL + " ValorContabil, " + Chr(13)
            SQL = SQL + " ValorContabilNC, " + Chr(13)
            SQL = SQL + " PautaFiscal, " + Chr(13)
            SQL = SQL + " IcmsOperacao, " + Chr(13)
            SQL = SQL + " IcmsOperacao1, " + Chr(13)
            SQL = SQL + " IcmsOperacao2, " + Chr(13)
            SQL = SQL + " IcmsOperacao3, " + Chr(13)
            SQL = SQL + " TipoTributacaoIcms, " + Chr(13)
            SQL = SQL + " BaseCalculoIcms, " + Chr(13)
            SQL = SQL + " IcmsBaseSimples, " + Chr(13)
            SQL = SQL + " BaseCalculoIcmsNC, " + Chr(13)
            SQL = SQL + " AliquotaIcms, " + Chr(13)
            SQL = SQL + " AliquotaSimples, " + Chr(13)
            SQL = SQL + " ImpostoIcms, " + Chr(13)
            SQL = SQL + " IcmsImpostoSimples, " + Chr(13)
            SQL = SQL + " IsentasIcms, " + Chr(13)
            SQL = SQL + " OutrasIcms, " + Chr(13)
            SQL = SQL + " IcmsST, " + Chr(13)
            SQL = SQL + " ValorIcmsDifal, " + Chr(13)
            'processo 250762
            SQL = SQL + " Fecp, " + Chr(13)
            SQL = SQL + " FecpSt, " + Chr(13)
            SQL = SQL + " Complemento, " + Chr(13)
            SQL = SQL + " IpiOperacao, " + Chr(13)
            SQL = SQL + " IpiOperacao1, " + Chr(13)
            SQL = SQL + " IpiOperacao2, " + Chr(13)
            SQL = SQL + " IpiOperacao3, " + Chr(13)
            SQL = SQL + " TipoTributacaoIpi, " + Chr(13)
            SQL = SQL + " BaseCalculoIpi, " + Chr(13)
            SQL = SQL + " AliquotaIpi, " + Chr(13)
            SQL = SQL + " ImpostoIpi, " + Chr(13)
            SQL = SQL + " IsentasIpi, " + Chr(13)
            SQL = SQL + " OutrasIpi, " + Chr(13)
            SQL = SQL + " Observacao) " + Chr(13)
            SQL = SQL + " VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(TblConsEstgems("Registro")) + ", " + Chr(13)                      'Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                           'Empresa
            SQL = SQL + MSqlStr(MNull(TblConsEstgems("UsuarioCadastro"))) + ", " + Chr(13)        'Usuario
            SQL = SQL + MSqlStr(TblConsEstgems("RegFiscal")) + ", " + Chr(13)                     'RegFiscal
            MascTip = "##/##/####": MascCpo = TblConsEstgems("Data"): Mascara
            SQL = SQL + MascRetSql + ", " + Chr(13)                                               'DataEntrada
            MascTip = "##/##/####": MascCpo = TblConsEstgems("DocumentoData"): Mascara
            SQL = SQL + MascRetSql + ", " + Chr(13)                                               'DataEmissao
            SQL = SQL + MSqlStr(TblConsEstgems("DocumentoEspecie")) + ", " + Chr(13)              'Especie
            SQL = SQL + MSqlStr(Right(TblConsEstgems("Documento"), 6)) + ", " + Chr(13)                    'Numeracao
            
            If Not (IsNull(TblConsEstgems("DocumentoSerie"))) Then
                SQL = SQL + MSqlStr(TblConsEstgems("DocumentoSerie")) + ", " + Chr(13)            'Serie
            Else
                SQL = SQL + MSqlStr("") + ", " + Chr(13)                                          'Serie
            End If
            SQL = SQL + MSqlStr(TblConsEstgems("DocumentoEmitente")) + ", " + Chr(13)             'Fornecedor
            SQL = SQL + MSqlStr(TblConsEstgems("TipoMovimento")) + ", " + Chr(13)                 'TipoMovimento
            SQL = SQL + MSqlStr(TblConsEstgems("Decreto")) + ", " + Chr(13)                       'Decreto
            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                            'NaturezaDip
            SQL = SQL + MSqlStr(TblConsEstgems("Cfop")) + ", " + Chr(13)                          'Cfop
            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                            'Ciopi
            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                            'Referencia
            SQL = SQL + MSqlStr(TblConsEstgems("UF")) + ", " + Chr(13)                            'UF
            '************************************************************************************************************************
            If TblConsEstgems("PautaFiscal") <> 0 And TblConsEstgems("BaseIcms") <> 0 Then
                Pauta = TblConsEstgems("PautaFiscal") - TblConsEstgems("BaseIcms")
            Else
                Pauta = 0
            End If
            If TblConsEstgems("SituacaoDocfiscal") = 6 And TblConsEstgems("ValorContabilGems") = 0 Then
                SQL = SQL + MSqlNum(TblConsEstgems("ValorContabilGems")) + "," + Chr(13)
            
            Else
                SQL = SQL + MSqlNum(TblConsEstgems("Contabil") - Pauta) + ", " + Chr(13)              'ValorContabil
            End If
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'ValorContabilNC
            '************************************************************************************************************************
            SQL = SQL + MSqlNum(TblConsEstgems("PautaFiscal")) + ", " + Chr(13)                   'PautaFiscal
            '************************************************************************************************************************
            TotOperacao = TblConsEstgems("IcmsBase") + TblConsEstgems("IcmsOutras") + TblConsEstgems("IcmsIsento")
            SQL = SQL + MSqlNum(TotOperacao) + ", " + Chr(13)                                     'IcmsOperacao
            If MVal(TblConsEstgems("IcmsOutras")) <> 0 Or TotOperacao = 0 Then
                Tip = "3"
            End If
            If MVal(TblConsEstgems("IcmsIsento")) <> 0 Then
                Tip = "2"
            End If
            If MVal(TblConsEstgems("IcmsBase")) <> 0 Then
                Tip = "1"
            End If
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsBase") - Pauta) + ", " + Chr(13)              'IcmsOperacao1
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsIsento")) + ", " + Chr(13)                    'IcmsOperacao2
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsOutras")) + ", " + Chr(13)                    'IcmsOperacao3
            SQL = SQL + MSqlStr(Tip) + ", " + Chr(13)                                             'TipoTributacaoIcms
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsBase") - Pauta) + ", " + Chr(13)              'BaseCalculoIcms
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsBaseSimples")) + ", " + Chr(13)               'BaseCalculoIcmsSimples
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'BaseCalculoIcmsNC
            SQL = SQL + MSqlNum(TblConsEstgems("Aliquota")) + ", " + Chr(13)                      'AliquotaIcms
            SQL = SQL + MSqlNum(TblConsEstgems("AliquotaSimples")) + ", " + Chr(13)               'AliquotaIcmsSimples
            Imposto = MVal(TblConsEstgems("IcmsImposto"))
            ImpostoSimples = MVal(TblConsEstgems("IcmsImpostoSimples"))
            If Right(TblConsEstgems("Cfop"), 3) = "604" Then Imposto = TblConsEstgems("Icms")
            '*****************************************************************************************************************************************
            If CaminhoSistemaTerceiros = "VERDEMAR" Then
                If TblConsEstgems("Icms") <> 0 And TblConsEstgems("Aliquota") = 0 And TblConsEstgems("Contabil") = 0 Then Imposto = TblConsEstgems("Icms")
            End If
            '*****************************************************************************************************************************************
            SQL = SQL + MSqlNum(Imposto) + ", " + Chr(13)                                         'ImpostoIcms
            SQL = SQL + MSqlNum(ImpostoSimples) + ", " + Chr(13)                                  'ImpostoIcmsSimples
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsIsento")) + ", " + Chr(13)                    'IsentasIcms
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsOutras")) + ", " + Chr(13)                    'OutrasIcms
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsSt")) + ", " + Chr(13)                        'IcmsST
            SQL = SQL + MSqlNum(TblConsEstgems("ValorIcmsDifal")) + ", " + Chr(13)                'ValorIcmsDifal
            'processo 250762
            SQL = SQL + MSqlNum(TblConsEstgems("Fecp")) + ", " + Chr(13)                          'Fecp
            SQL = SQL + MSqlNum(TblConsEstgems("FecpSt")) + ", " + Chr(13)                        'FecpSt
            COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsEstgems("IcmsOutras"))
            SQL = SQL + MSqlNum(COMPLEMENTO) + ", " + Chr(13)                                     'Complemento
            TotOperacao = TblConsEstgems("IpiBase") + TblConsEstgems("IpiOutras") + TblConsEstgems("IpiIsento")
            SQL = SQL + MSqlNum(TotOperacao) + ", " + Chr(13)                                     'IpiOperacao
            If MVal(TblConsEstgems("IpiOutras")) <> 0 Or TotOperacao = 0 Then
                Tip = "3"
            End If
            If MVal(TblConsEstgems("IpiIsento")) <> 0 Then
                Tip = "2"
            End If
            If MVal(TblConsEstgems("IpiBase")) <> 0 Then
                Tip = "1"
            End If
            SQL = SQL + MSqlNum(TblConsEstgems("IpiBase")) + ", " + Chr(13)                       'IpiOperacao1
            SQL = SQL + MSqlNum(TblConsEstgems("IpiIsento")) + ", " + Chr(13)                     'IpiOperacao2
            SQL = SQL + MSqlNum(TblConsEstgems("IpiOutras")) + ", " + Chr(13)                     'IpiOperacao3
            SQL = SQL + MSqlStr(Tip) + ", " + Chr(13)                                             'TipoTributacaoIpi
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'BaseCalculoIpi
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'AliquotaIpi
            SQL = SQL + MSqlNum(TblConsEstgems("IpiImposto")) + ", " + Chr(13)                    'ImpostoIpi
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'IsentasIpi
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'OutrasIpi
            SQL = SQL + MSqlStr(" ") + ") "                                                       'Observacao
            AbreTabela.SqlSELECT (SQL)
            AbreTabela.SqlSELECT (Replace(Replace(UCase(SQL), UCase("Tmp"), ""), "T" + UsuarioCodigo + "_", ""))
            TblConsEstgems.MoveNext
        Wend
    End If
    Set TblConsEstgems = Nothing
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Max
    '****************************************************************************************************************************
    Me.Caption = "TOTALIZANDO IMPOSTO ...": DoEvents
    '****************************************************************************************************************************
    SomaFcp
    '****************************************************************************************************************************
    SQL = " SELECT SUM(ImpostoIcms),SUM(IcmsImpostoSimples),SUM(ValorIcmsDifal)  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "  T" + UsuarioCodigo + "_LivEntradaApuTmp " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    ImpostoEntIcms = MVal(TblCons(0)) + FcpEntradaBase
    ImpostoEntSimplesIcms = MVal(TblCons(1))
    NomeImpostoEntSimplesIcms = ""
    If ImpostoEntSimplesIcms <> 0 Then
        NomeImpostoEntSimplesIcms = "CREDITO DE ICMS DE SIMPLES NACIONAL"
    End If
    ValorIcmsDifal = MVal(TblCons(2))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(ValorIcms)  " + Chr(13)
    SQL = SQL + " FROM   LivCte" + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    SQL = SQL + " AND    Situacao NOT IN ('02', '05')" + Chr(13)
    SQL = SQL + " AND    Emissao BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    Set TblConsLivCte = AbreTabela.SqlSELECT(SQL)
    NomeAjOutrosCreditos = ""
    NomeAjOutrosCreditosPresumido = ""
    If EmpresaUF = "RO" Then
        AjOutrosCreditos = Round(MVal(TblConsLivCte(0)) * 1.2, 2)
        NomeAjOutrosCreditos = "ESTORNO DE DÉBITO - ICMS TRANSPORTE"
        AjOutrosCreditosPresumido = Round(MVal(TblConsLivCte(0)) * 0.2, 2)
        NomeAjOutrosCreditosPresumido = "CREDITO PRESUMIDO 20% CONV IN 106/96"
    End If
    Set TblConsLivCte = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(ImpostoIcms) " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "  T" + UsuarioCodigo + "_LivSaidaApuTmp " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    ImpostoSaiIcms = MVal(TblCons(0))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If Regime = "SIMPLES NACIONAL" Then
        '****************************************************************************************************************************
        SQL = " SELECT SUM(IcmsImpostoSimples) AS IcmsImpostoSimples " + Chr(13)
        SQL = SQL + " FROM (" + Chr(13)
        SQL = SQL + "       SELECT SUM(NVL(F.IcmsImpostoSimples,0)) AS IcmsImpostoSimples " + Chr(13)
        SQL = SQL + "       FROM VendaPedido V," + Chr(13)
        SQL = SQL + "            VendaPedidoFiscais F" + Chr(13)
        SQL = SQL + "       WHERE V.Registro = F.Registro" + Chr(13)
        SQL = SQL + "      " + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
        SQL = SQL + "       AND   V.SituacaoDocFiscal NOT IN ('02', '04', '05')" + Chr(13)
        SQL = SQL + "       AND   V.DataPedido BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
        SQL = SQL + "       UNION ALL " + Chr(13)
        SQL = SQL + "       SELECT SUM(NVL(F.IcmsImpostoSimples,0)) AS IcmsImpostoSimples " + Chr(13)
        SQL = SQL + "       FROM VendaEcf V," + Chr(13)
        SQL = SQL + "            VendaEcfFiscais F" + Chr(13)
        SQL = SQL + "       WHERE V.Registro = F.Registro" + Chr(13)
        SQL = SQL + "      " + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
        SQL = SQL + "       AND   V.Data BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
        SQL = SQL + "      )" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        ImpostoSaiIcms = ImpostoSaiIcms + MVal(TblCons(0))
        Set TblCons = Nothing
        '****************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    '******************************************* RESUMO POR ESTADO (DENTRO E FORA) **********************************************
    '****************************************************************************************************************************
    SQL = " DELETE LivSaldoApuAliq"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT AliquotaIcms+NVL(AliquotaSimples,0) AS Aliquota, " + Chr(13)
    SQL = SQL + " (CASE WHEN UF ='IM' THEN 'EX' ELSE (CASE WHEN UF = '" + EmpresaUF + "' THEN '" + EmpresaUF + "' ELSE 'OU' END) END) AS UF," + Chr(13)
    SQL = SQL + " SUM(BaseCalculoIcms) AS BaseCalculoIcms," + Chr(13)
    'processo 250762
    SQL = SQL + " SUM(ImpostoIcms+Fecp) AS ImpostoIcms " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "  T" + UsuarioCodigo + "_LivEntradaApuTmp " + Chr(13)
    SQL = SQL + " WHERE ImpostoIcms > 0 " + Chr(13)
    SQL = SQL + " GROUP BY AliquotaIcms+NVL(AliquotaSimples,0) ,(CASE WHEN UF ='IM' THEN 'EX' ELSE (CASE WHEN UF = '" + EmpresaUF + "' THEN '" + EmpresaUF + "' ELSE 'OU' END ) END) "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
          SQL = "INSERT INTO LivSaldoApuAliq (Empresa,MesAno,Uf,Aliquota,BaseCalculoEnt,ImpostoEnt,BaseCalculoSai,ImpostoSai)"
          SQL = SQL + " VALUES ("
          SQL = SQL + MSqlStr(Empresa) + ","
          SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ","
          SQL = SQL + MSqlStr(TblCons("UF")) + ","
          SQL = SQL + MSqlNum(TblCons("Aliquota")) + ","
          SQL = SQL + MSqlNum(TblCons("BaseCalculoIcms")) + ","
          SQL = SQL + MSqlNum(TblCons("ImpostoIcms")) + ","
          SQL = SQL + MSqlNum("0") + ","
          SQL = SQL + MSqlNum("0") + ")"
          AbreTabela.SqlSELECT (SQL)
          TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT AliquotaIcms AS Aliquota,(CASE WHEN UF = 'EX' THEN 'EX' ELSE (CASE WHEN UF = '" + EmpresaUF + "' THEN '" + EmpresaUF + "' ELSE 'OU' END) END) AS UF,SUM(BaseCalculoIcms) AS BaseCalculoIcms,SUM(ImpostoIcms) AS ImpostoIcms " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "  T" + UsuarioCodigo + "_LivSaidaApuTmp " + Chr(13)
    SQL = SQL + " WHERE ImpostoIcms > 0 " + Chr(13)
    SQL = SQL + " GROUP BY AliquotaIcms,(CASE WHEN UF = 'EX' THEN 'EX' ELSE (CASE WHEN UF = '" + EmpresaUF + "' THEN '" + EmpresaUF + "' ELSE 'OU' END) END)"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            SQL = "SELECT * FROM  LivSaldoApuAliq "
            SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
            SQL = SQL + " AND Aliquota = " + MSqlNum(TblCons("Aliquota"))
            SQL = SQL + " AND UF = " + MSqlStr(TblCons("UF"))
            Set TblConsoK = AbreTabela.SqlSELECT(SQL)
            If TblConsoK.EOF Then
                SQL = "INSERT INTO LivSaldoApuAliq (Empresa,MesAno,Uf,Aliquota,BaseCalculoEnt,ImpostoEnt,BaseCalculoSai,ImpostoSai)"
                SQL = SQL + " VALUES ("
                SQL = SQL + MSqlStr(Empresa) + ","
                SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ","
                SQL = SQL + MSqlStr(TblCons("UF")) + ","
                SQL = SQL + MSqlNum(TblCons("Aliquota")) + ","
                SQL = SQL + MSqlNum("0") + ","
                SQL = SQL + MSqlNum("0") + ","
                SQL = SQL + MSqlNum(TblCons("BaseCalculoIcms")) + ","
                SQL = SQL + MSqlNum(TblCons("ImpostoIcms")) + ")"
                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = "UPDATE LivSaldoApuAliq SET"
                SQL = SQL + " BaseCalculoSai = " + MSqlNum(TblCons("BaseCalculoIcms")) + ","
                SQL = SQL + " ImpostoSai = " + MSqlNum(TblCons("ImpostoIcms"))
                SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
                SQL = SQL + " AND Aliquota = " + MSqlNum(TblCons("Aliquota"))
                SQL = SQL + " AND UF = " + MSqlStr(TblCons("UF"))
                AbreTabela.SqlSELECT (SQL)
            End If
            Set TblConsoK = Nothing
            TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Caption = "TOTALIZANDO RESUMO POR ESTADO ...": DoEvents
    '****************************************************************************************************************************

    '****************************************************************************************************************************
    '******************************************* RESUMO POR ESTADO  (UF) ********************************************************
    '****************************************************************************************************************************
    SQL = " DELETE LivSaldoApuAlUf"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT NVL(UF,'" + EmpresaUF + "') AS UF," + Chr(13)
    SQL = SQL + " SUM(ValorContabil) AS ValorContabil," + Chr(13)
    SQL = SQL + " SUM(BaseCalculoIcms) AS BaseCalculoIcms," + Chr(13)
    'processo 250762
    SQL = SQL + " SUM(ImpostoIcms+Fecp) AS ImpostoIcms," + Chr(13)
    SQL = SQL + " SUM(IsentasIcms) AS IsentasIcms," + Chr(13)
    SQL = SQL + " SUM(OutrasIcms) AS OutrasIcms " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "  T" + UsuarioCodigo + "_LivEntradaApuTmp " + Chr(13)
    SQL = SQL + " GROUP BY NVL(UF,'" + EmpresaUF + "')"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
          SQL = "INSERT INTO LivSaldoApuAlUf (Empresa,MesAno,Uf,VrContabilEnt,BaseCalculoEnt,ImpostoEnt,IsentasEnt,OutrasEnt,VrContabilSai,BaseCalculoSai,ImpostoSai,IsentasSai,OutrasSai)"
          SQL = SQL + " VALUES ("
          SQL = SQL + MSqlStr(Empresa) + ","
          SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ","
          SQL = SQL + MSqlStr(TblCons("UF")) + ","
          SQL = SQL + MSqlNum(TblCons("ValorContabil")) + ","
          SQL = SQL + MSqlNum(TblCons("BaseCalculoIcms")) + ","
          SQL = SQL + MSqlNum(TblCons("ImpostoIcms")) + ","
          SQL = SQL + MSqlNum(TblCons("IsentasIcms")) + ","
          SQL = SQL + MSqlNum(TblCons("OutrasIcms")) + ","
          SQL = SQL + MSqlNum("0") + ","
          SQL = SQL + MSqlNum("0") + ","
          SQL = SQL + MSqlNum("0") + ","
          SQL = SQL + MSqlNum("0") + ","
          SQL = SQL + MSqlNum("0") + ")"
          AbreTabela.SqlSELECT (SQL)
          TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT NVL(UF,'" + EmpresaUF + "') AS UF," + Chr(13)
    SQL = SQL + " SUM(ValorContabil) AS ValorContabil," + Chr(13)
    SQL = SQL + " SUM(BaseCalculoIcms) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " SUM(ImpostoIcms) AS ImpostoIcms," + Chr(13)
    SQL = SQL + " SUM(IsentasIcms) AS IsentasIcms," + Chr(13)
    SQL = SQL + " SUM(OutrasIcms) AS OutrasIcms " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "  T" + UsuarioCodigo + "_LivSaidaApuTmp " + Chr(13)
    SQL = SQL + " GROUP BY NVL(UF,'" + EmpresaUF + "')"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            SQL = "SELECT * FROM  LivSaldoApuAlUf "
            SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
            SQL = SQL + " AND UF = " + MSqlStr(TblCons("UF"))
            Set TblConsoK = AbreTabela.SqlSELECT(SQL)
            If TblConsoK.EOF Then
                SQL = "INSERT INTO LivSaldoApuAlUf (Empresa,MesAno,Uf,VrContabilEnt,BaseCalculoEnt,ImpostoEnt,IsentasEnt,OutrasEnt,VrContabilSai,BaseCalculoSai,ImpostoSai,IsentasSai,OutrasSai)"
                SQL = SQL + " VALUES ("
                SQL = SQL + MSqlStr(Empresa) + ","
                SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ","
                SQL = SQL + MSqlStr(TblCons("UF")) + ","
                SQL = SQL + MSqlNum("0") + ","
                SQL = SQL + MSqlNum("0") + ","
                SQL = SQL + MSqlNum("0") + ","
                SQL = SQL + MSqlNum("0") + ","
                SQL = SQL + MSqlNum("0") + ","
                SQL = SQL + MSqlNum(TblCons("ValorContabil")) + ","
                SQL = SQL + MSqlNum(TblCons("BaseCalculoIcms")) + ","
                SQL = SQL + MSqlNum(TblCons("ImpostoIcms")) + ","
                SQL = SQL + MSqlNum(TblCons("IsentasIcms")) + ","
                SQL = SQL + MSqlNum(TblCons("OutrasIcms")) + ")"
                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = "UPDATE LivSaldoApuAlUf SET"
                SQL = SQL + " VrContabilSai = " + MSqlNum(TblCons("ValorContabil")) + ","
                SQL = SQL + " BaseCalculoSai = " + MSqlNum(TblCons("BaseCalculoIcms")) + ","
                SQL = SQL + " ImpostoSai = " + MSqlNum(TblCons("ImpostoIcms")) + ","
                SQL = SQL + " IsentasSai = " + MSqlNum(TblCons("IsentasIcms")) + ","
                SQL = SQL + " OutrasSai = " + MSqlNum(TblCons("OutrasIcms"))
                SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
                SQL = SQL + " AND UF = " + MSqlStr(TblCons("UF"))
                AbreTabela.SqlSELECT (SQL)
            End If
            Set TblConsoK = Nothing
            TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Caption = "TOTALIZANDO RESUMO POR CFOP ...": DoEvents
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    '******************************************* RESUMO POR CFOP  ***************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE LivSaldoApuCfop"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT NVL(Cfop,'0000') AS Cfop," + Chr(13)
    SQL = SQL + " SUM(ValorContabil) AS ValorContabil," + Chr(13)
    SQL = SQL + " SUM(BaseCalculoIcms) AS BaseCalculoIcms," + Chr(13)
   'processo 250762
    SQL = SQL + " SUM(ImpostoIcms+Fecp) AS ImpostoIcms ," + Chr(13)
    SQL = SQL + " SUM(IsentasIcms) AS IsentasIcms," + Chr(13)
    SQL = SQL + " SUM(OutrasIcms) AS OutrasIcms " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "  T" + UsuarioCodigo + "_LivEntradaApuTmp " + Chr(13)
    SQL = SQL + " GROUP BY NVL(Cfop,'0000')"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
          SQL = "INSERT INTO LivSaldoApuCfop (Empresa,MesAno,Cfop,VrContabilEnt,BaseCalculoEnt,ImpostoEnt,IsentasEnt,OutrasEnt,VrContabilSai,BaseCalculoSai,ImpostoSai,IsentasSai,OutrasSai)"
          SQL = SQL + " VALUES ("
          SQL = SQL + MSqlStr(Empresa) + ","
          SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ","
          SQL = SQL + MSqlStr(TblCons("Cfop")) + ","
          SQL = SQL + MSqlNum(TblCons("ValorContabil")) + ","
          SQL = SQL + MSqlNum(TblCons("BaseCalculoIcms")) + ","
          SQL = SQL + MSqlNum(TblCons("ImpostoIcms")) + ","
          SQL = SQL + MSqlNum(TblCons("IsentasIcms")) + ","
          SQL = SQL + MSqlNum(TblCons("OutrasIcms")) + ","
          SQL = SQL + MSqlNum("0") + ","
          SQL = SQL + MSqlNum("0") + ","
          SQL = SQL + MSqlNum("0") + ","
          SQL = SQL + MSqlNum("0") + ","
          SQL = SQL + MSqlNum("0") + ")"
          AbreTabela.SqlSELECT (SQL)
          TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT NVL(Cfop,'0000') AS Cfop," + Chr(13)
    SQL = SQL + " SUM(ValorContabil) AS ValorContabil," + Chr(13)
    SQL = SQL + " SUM(BaseCalculoIcms) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " SUM(ImpostoIcms) AS ImpostoIcms," + Chr(13)
    SQL = SQL + " SUM(IsentasIcms) AS IsentasIcms," + Chr(13)
    SQL = SQL + " SUM(OutrasIcms) AS OutrasIcms " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "  T" + UsuarioCodigo + "_LivSaidaApuTmp " + Chr(13)
    SQL = SQL + " GROUP BY NVL(Cfop,'0000')"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            SQL = "SELECT * FROM  LivSaldoApuCfop "
            SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
            SQL = SQL + " AND Cfop = " + MSqlStr(TblCons("Cfop"))
            Set TblConsoK = AbreTabela.SqlSELECT(SQL)
            If TblConsoK.EOF Then
                SQL = "INSERT INTO LivSaldoApuCfop (Empresa,MesAno,Cfop,VrContabilEnt,BaseCalculoEnt,ImpostoEnt,IsentasEnt,OutrasEnt,VrContabilSai,BaseCalculoSai,ImpostoSai,IsentasSai,OutrasSai)"
                SQL = SQL + " VALUES ("
                SQL = SQL + MSqlStr(Empresa) + ","
                SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ","
                SQL = SQL + MSqlStr(TblCons("Cfop")) + ","
                SQL = SQL + MSqlNum("0") + ","
                SQL = SQL + MSqlNum("0") + ","
                SQL = SQL + MSqlNum("0") + ","
                SQL = SQL + MSqlNum("0") + ","
                SQL = SQL + MSqlNum("0") + ","
                SQL = SQL + MSqlNum(TblCons("ValorContabil")) + ","
                SQL = SQL + MSqlNum(TblCons("BaseCalculoIcms")) + ","
                SQL = SQL + MSqlNum(TblCons("ImpostoIcms")) + ","
                SQL = SQL + MSqlNum(TblCons("IsentasIcms")) + ","
                SQL = SQL + MSqlNum(TblCons("OutrasIcms")) + ")"
                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = "UPDATE LivSaldoApuCfop SET"
                SQL = SQL + " VrContabilSai = " + MSqlNum(TblCons("ValorContabil")) + ","
                SQL = SQL + " BaseCalculoSai = " + MSqlNum(TblCons("BaseCalculoIcms")) + ","
                SQL = SQL + " ImpostoSai = " + MSqlNum(TblCons("ImpostoIcms")) + ","
                SQL = SQL + " IsentasSai = " + MSqlNum(TblCons("IsentasIcms")) + ","
                SQL = SQL + " OutrasSai = " + MSqlNum(TblCons("OutrasIcms"))
                SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
                SQL = SQL + " AND Cfop = " + MSqlStr(TblCons("Cfop"))
                AbreTabela.SqlSELECT (SQL)
            End If
            Set TblConsoK = Nothing
            TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "TOTALIZANDO RESUMO POR CFOP X UFS...": DoEvents
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '******************************************* RESUMO POR CFOP e ESTADO (UF) **************************************************
    '****************************************************************************************************************************
    SQL = " DELETE LivSaldoApuCfopUf"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT NVL(Cfop,'0000') AS Cfop," + Chr(13)
    SQL = SQL + " NVL(UF,'" + EmpresaUF + "') AS UF," + Chr(13)
    SQL = SQL + " SUM(ValorContabil) AS ValorContabil," + Chr(13)
    SQL = SQL + " SUM(BaseCalculoIcms) AS BaseCalculoIcms," + Chr(13)
    'processo 250762
    SQL = SQL + " SUM(ImpostoIcms+Fecp) AS ImpostoIcms, " + Chr(13)
    SQL = SQL + " SUM(IsentasIcms) AS IsentasIcms," + Chr(13)
    SQL = SQL + " SUM(OutrasIcms) AS OutrasIcms " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "  T" + UsuarioCodigo + "_LivEntradaApuTmp " + Chr(13)
    SQL = SQL + " GROUP BY NVL(Cfop,'0000'), NVL(UF,'" + EmpresaUF + "')"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
          SQL = "INSERT INTO LivSaldoApuCfopUf (Empresa,MesAno,Cfop,Uf,VrContabilEnt,BaseCalculoEnt,ImpostoEnt,IsentasEnt,OutrasEnt,VrContabilSai,BaseCalculoSai,ImpostoSai,IsentasSai,OutrasSai)"
          SQL = SQL + " VALUES ("
          SQL = SQL + MSqlStr(Empresa) + ","
          SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ","
          SQL = SQL + MSqlStr(TblCons("Cfop")) + ","
          SQL = SQL + MSqlStr(TblCons("UF")) + ","
          SQL = SQL + MSqlNum(TblCons("ValorContabil")) + ","
          SQL = SQL + MSqlNum(TblCons("BaseCalculoIcms")) + ","
          SQL = SQL + MSqlNum(TblCons("ImpostoIcms")) + ","
          SQL = SQL + MSqlNum(TblCons("IsentasIcms")) + ","
          SQL = SQL + MSqlNum(TblCons("OutrasIcms")) + ","
          SQL = SQL + MSqlNum("0") + ","
          SQL = SQL + MSqlNum("0") + ","
          SQL = SQL + MSqlNum("0") + ","
          SQL = SQL + MSqlNum("0") + ","
          SQL = SQL + MSqlNum("0") + ")"
          AbreTabela.SqlSELECT (SQL)
          TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT NVL(Cfop,'0000') AS Cfop," + Chr(13)
    SQL = SQL + " NVL(UF,'" + EmpresaUF + "') AS UF," + Chr(13)
    SQL = SQL + " SUM(ValorContabil) AS ValorContabil," + Chr(13)
    SQL = SQL + " SUM(BaseCalculoIcms) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " SUM(ImpostoIcms) AS ImpostoIcms," + Chr(13)
    SQL = SQL + " SUM(IsentasIcms) AS IsentasIcms," + Chr(13)
    SQL = SQL + " SUM(OutrasIcms) AS OutrasIcms " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "  T" + UsuarioCodigo + "_LivSaidaApuTmp " + Chr(13)
    SQL = SQL + " GROUP BY NVL(Cfop,'0000'), NVL(UF,'" + EmpresaUF + "')"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            SQL = "SELECT * FROM  LivSaldoApuCfopUf "
            SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
            SQL = SQL + " AND Cfop = " + MSqlStr(TblCons("Cfop"))
            SQL = SQL + " AND UF = " + MSqlStr(TblCons("UF"))
            Set TblConsoK = AbreTabela.SqlSELECT(SQL)
            If TblConsoK.EOF Then
                SQL = "INSERT INTO LivSaldoApuCfopUf (Empresa,MesAno,Cfop,Uf,VrContabilEnt,BaseCalculoEnt,ImpostoEnt,IsentasEnt,OutrasEnt,VrContabilSai,BaseCalculoSai,ImpostoSai,IsentasSai,OutrasSai)"
                SQL = SQL + " VALUES ("
                SQL = SQL + MSqlStr(Empresa) + ","
                SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ","
                SQL = SQL + MSqlStr(TblCons("Cfop")) + ","
                SQL = SQL + MSqlStr(TblCons("UF")) + ","
                SQL = SQL + MSqlNum("0") + ","
                SQL = SQL + MSqlNum("0") + ","
                SQL = SQL + MSqlNum("0") + ","
                SQL = SQL + MSqlNum("0") + ","
                SQL = SQL + MSqlNum("0") + ","
                SQL = SQL + MSqlNum(TblCons("ValorContabil")) + ","
                SQL = SQL + MSqlNum(TblCons("BaseCalculoIcms")) + ","
                SQL = SQL + MSqlNum(TblCons("ImpostoIcms")) + ","
                SQL = SQL + MSqlNum(TblCons("IsentasIcms")) + ","
                SQL = SQL + MSqlNum(TblCons("OutrasIcms")) + ")"
                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = "UPDATE LivSaldoApuCfopUf SET"
                SQL = SQL + " VrContabilSai = " + MSqlNum(TblCons("ValorContabil")) + ","
                SQL = SQL + " BaseCalculoSai = " + MSqlNum(TblCons("BaseCalculoIcms")) + ","
                SQL = SQL + " ImpostoSai = " + MSqlNum(TblCons("ImpostoIcms")) + ","
                SQL = SQL + " IsentasSai = " + MSqlNum(TblCons("IsentasIcms")) + ","
                SQL = SQL + " OutrasSai = " + MSqlNum(TblCons("OutrasIcms"))
                SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
                SQL = SQL + " AND Cfop = " + MSqlStr(TblCons("Cfop"))
                SQL = SQL + " AND UF = " + MSqlStr(TblCons("UF"))
                AbreTabela.SqlSELECT (SQL)
            End If
            Set TblConsoK = Nothing
            TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Caption = "CALCULANDO ...": DoEvents
    '****************************************************************************************************************************
    Calcular
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT Count(*) FROM (" + Chr(13)
    SQL = SQL + " SELECT P.Registro" + Chr(13)
    SQL = SQL + " FROM VendaPedido P, CadEmpresa Ca, Cep C" + Chr(13)
    SQL = SQL + " WHERE P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND P.Empresa = Ca.Codigo" + Chr(13)
    SQL = SQL + " AND Ca.Cep = C.Codigo" + Chr(13)
    SQL = SQL + " AND P.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND SUBSTR(P.Cfop,2,3) IN ('602', '605')" + Chr(13)
    SQL = SQL + " AND P.Registro IN (SELECT Registro FROM VendapedidospedObs)" + Chr(13)
    SQL = SQL + " AND C.Uf IN ('RN', 'PA', 'MS', 'ES', 'AM', 'RO', 'RS', 'RJ', 'AL', 'GO', 'MA', 'MG', 'PB', 'PR', 'SC', 'SE')"
    SQL = SQL + " UNION" + Chr(13)
    SQL = SQL + " SELECT E.Registro" + Chr(13)
    SQL = SQL + " FROM EstGems E, Cadempresa Ce, Cep D" + Chr(13)
    SQL = SQL + " WHERE E.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND E.Empresa = Ce.Codigo" + Chr(13)
    SQL = SQL + " AND D.Codigo = Ce.Cep" + Chr(13)
    SQL = SQL + " AND E.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND SUBSTR(E.Cfop,2,3) IN ('602', '605')" + Chr(13)
    SQL = SQL + " AND E.Registro IN (SELECT Registro FROM EstgemsspedObs)" + Chr(13)
    SQL = SQL + " AND D.Uf IN ('RN', 'PA', 'MS', 'ES', 'AM', 'RO', 'RS', 'RJ', 'AL', 'GO', 'MA', 'MG', 'PB', 'PR', 'SC', 'SE'))A"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If (TblCons(0) = 0) Then
        Centralizacao
    End If
    '****************************************************************************************************************************
    If EmpresaUF = "RN" Or EmpresaUF = "PA" Or EmpresaUF = "MS" Or EmpresaUF = "ES" Or EmpresaUF = "AM" Or EmpresaUF = "RO" Or EmpresaUF = "RS" Or EmpresaUF = "RJ" Or EmpresaUF = "AL" Or EmpresaUF = "GO" Or EmpresaUF = "MA" Or EmpresaUF = "MG" Or EmpresaUF = "PB" Or EmpresaUF = "PR" Or EmpresaUF = "SC" Or EmpresaUF = "SE" Then
        BuscarObsFiscais
        CmdSped_Click
        CmdSpedOk_Click
    End If
    '****************************************************************************************************************************
    ObrigacaoFiscal TblWorkEmp("Data"), TblWorkEmp("Data"), "APURAÇÃO", "GERAÇÃO"
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Me.Caption = Titulo: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    StatusBotao = 1
    '****************************************************************************************************************************
    CmdSped.Visible = False
    CmdFiltrar.Visible = False
    CmdImpOk.Visible = False
    CmdP9.Visible = False
    CmdImpCancel.Visible = False
    CmdSpedE115.Visible = False
    '****************************************************************************************************************************
    CmdOk.Visible = True
    '****************************************************************************************************************************
    FraValores.Enabled = True
End Sub
Private Sub GiaSaidas()
    Screen.MousePointer = 0
    Termometro.Visible = False
End Sub
Private Sub CmdValidar_Click()
    Dim Linha As String
    ArqTxt = "C:\Linner\GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".TXT"
    ArqTmp = "C:\Linner\GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".TMP"
    ArqTem = "C:\Linner\GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".TEM"
    ArqPrf = "F:\Integrado\" + CaminhoOracle + "\TMP\GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".PRF"
    If ArquivExiste(ArqPrf) Then Kill ArqPrf
    Set Chamada = CreateObject("Wscript.Shell")
    Sort = "F:\UTIL\SORTCOM I 1000 CR-DELIM ; S " + ArqTxt + ";O " + ArqTmp + " ;K 1,27 DES;P0;G"
    Chamada.Run Sort, 0, 1
    Set Chamada = Nothing
    Open ArqTmp For Input As #1
    Open ArqTem For Output As #2
    Reg05% = 0: Reg10% = 0: Reg14% = 0: Reg18% = 0: Reg20% = 0: Reg25% = 0: Reg31% = 0
    While Not (EOF(1))
        Line Input #1, Linha
        If Mid$(Linha, 22, 2) = "01" Then
            Linha = Left$(Linha, InStr(Linha, "????") - 1)
            Linha = Linha + Right$("0000" + Mid$(Str$(Reg05%), 2, 4), 4)
            Reg05% = 0
            Reg10% = 0
            Reg14% = 0
            Reg18% = 0
            Reg20% = 0
            Reg25% = 0
            Reg31% = 0
            Print #2, Linha
            GoTo 10000
        End If
        If Mid$(Linha, 22, 2) = "05" Then
            Reg05% = Reg05% + 1
            Linha = Left$(Linha, InStr(Linha, "????") - 1)
            Linha = Linha + Right$("0000" + Mid$(Str$(Reg10%), 2, 4), 4)
            Linha = Linha + Right$("0000" + Mid$(Str$(Reg20%), 2, 4), 4)
            Linha = Linha + "0000"
            Linha = Linha + Right$("0000" + Mid$(Str$(Reg31%), 2, 4), 4)
            Reg10% = 0
            Reg14% = 0
            Reg18% = 0
            Reg20% = 0
            Reg25% = 0
            Reg31% = 0
        End If
        If Mid$(Linha, 22, 2) = "10" Then
            Reg10% = Reg10% + 1
            Linha = Left$(Linha, InStr(Linha, "????") - 1) + Right$("0000" + Mid$(Str$(Reg14%), 2, 4), 4)
            Reg14% = 0
            Reg18% = 0
            Reg20% = 0
            Reg25% = 0
        End If
        If Mid$(Linha, 22, 2) = "14" Then
            Reg14% = Reg14% + 1
            If Reg18% <> 0 Then
                Linha = Left$(Linha, InStr(Linha, "@") - 1) + "1" + Right$("0000" + Mid$(Str$(Reg18%), 2, 4), 4)
            Else
                Linha = Left$(Linha, InStr(Linha, "@") - 1) + "0" + Right$("0000" + Mid$(Str$(Reg18%), 2, 4), 4)
            End If
            Reg18% = 0
            Reg20% = 0
            Reg25% = 0
        End If
        If Mid$(Linha, 22, 2) = "18" Then Reg18% = Reg18% + 1
        If Mid$(Linha, 22, 2) = "20" Then
            Reg20% = Reg20% + 1
            Linha = Left$(Linha, InStr(Linha, "????") - 1) + Right$("0000" + Mid$(Str$(Reg25%), 2, 4), 4)
            Reg25% = 0
        End If
        If Mid$(Linha, 22, 2) = "25" Then Reg25% = Reg25% + 1
        If Mid$(Linha, 22, 2) = "31" Then Reg31% = Reg31% + 1
        Print #2, Linha
    Wend
10000
    Close
    Set Chamada = CreateObject("Wscript.Shell")
    Sort = "F:\UTIL\SORTCOM I 1000 CR-DELIM ; S " + ArqTem + ";O " + ArqTmp + " ;K 1,27;P0;G"
    Chamada.Run Sort, 0, 1
    Set Chamada = Nothing
    Open ArqPrf For Output As #2
    Open ArqTmp For Input As #1
    While Not (EOF(1))
        Line Input #1, Linha
        Print #2, Mid$(Linha, 22)
    Wend
    Close
    Set Chamada = CreateObject("Wscript.Shell")
    Chamada.Run "NotePad " + ArqPrf, 1, 0
    Set Chamada = Nothing
    Kill ArqTmp
    Kill ArqTem
End Sub
Private Sub SomaFcp()
  
        SQL = " SELECT COUNT(*)" + Chr(13)
        SQL = SQL + " FROM  LivCodApuracaoVrTmp" + Chr(13)
        SQL = SQL + " WHERE Codigo IN ('RJ050008','RO050010')" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) = 0 Then
            '*****************************************************************************************************************
            SQL = " SELECT SUM(NVL(A.Fcp,0)) AS Fcp" + Chr(13)
            SQL = SQL + " FROM  (" + Chr(13)
            SQL = SQL + "        SELECT" + Chr(13)
            SQL = SQL + "        SUM(NVL(I.Fecp,0)) AS Fcp" + Chr(13)
            SQL = SQL + "        FROM   VendaPedido V,VendaPedidoItem I" + Chr(13)
            SQL = SQL + "        WHERE V.Registro = I.Registro" + Chr(13)
            SQL = SQL + "        AND V.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + "        AND V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "        AND V.SituacaoDocFiscal NOT IN ('02', '04', '05')" + Chr(13)
            SQL = SQL + "        AND NVL(I.Fecp,0) > 0" + Chr(13)
            SQL = SQL + "        AND V.Tipomovimento in (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
            SQL = SQL + "        UNION ALL" + Chr(13)
            SQL = SQL + "        SELECT" + Chr(13)
            SQL = SQL + "        SUM(NVL (I.Valor_Fcp,0)) AS Fcp" + Chr(13)
            SQL = SQL + "        FROM  VendaEcf V,VendaEcfCupomItem I, VendaEcfCupom C" + Chr(13)
            SQL = SQL + "        WHERE V.Registro = I.Registro" + Chr(13)
            SQL = SQL + "        AND I.Registro = C.Registro" + Chr(13)
            SQL = SQL + "        AND I.Cupom = C.Cupom" + Chr(13)
            SQL = SQL + "        AND V.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + "        AND V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "        AND C.Situacao = '00'" + Chr(13)
            SQL = SQL + "        AND NVL(I.Valor_Fcp,0) > 0" + Chr(13)
            SQL = SQL + "       ) A" + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            FcpSaida = MVal(TblCons("Fcp"))
            Set TblCons = Nothing
            '*****************************************************************************************************************
            SQL = " SELECT SUM(NVL(A.Fcp,0)) AS Fcp" + Chr(13)
            SQL = SQL + " FROM  (" + Chr(13)
            SQL = SQL + "        SELECT" + Chr(13)
            SQL = SQL + "        SUM(-NVL(I.Fecp,0)) AS Fcp" + Chr(13)
            SQL = SQL + "        FROM  EstGems G,EstGemsItem I" + Chr(13)
            SQL = SQL + "        WHERE G.Registro = I.Registro" + Chr(13)
            SQL = SQL + "        AND G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + "        AND G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "        AND NVL(I.Fecp,0) > 0" + Chr(13)
            SQL = SQL + "        AND G.Tipomovimento in (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
            SQL = SQL + "       ) A" + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            FcpEntrada = -MVal(TblCons("Fcp"))
            Set TblCons = Nothing
            '*****************************************************************************************************************
            FcpSaidaBase = FcpSaida
            FcpEntradaBase = FcpEntrada
            '*****************************************************************************************************************
        End If
        Set TblCons = Nothing
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub TxtImpostoSaida_GotFocus()
    TxtImpostoSaida.SelStart = 0
    TxtImpostoSaida.SelLength = Len(TxtImpostoSaida)
    TxtImpostoSaida.BackColor = &H80000016
End Sub
Private Sub TxtImpostoSaida_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtImpostoSaida_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtImpostoSaida_LostFocus()
    TxtImpostoSaida.BackColor = &H80000005
    TxtImpostoSaida = MVal(TxtImpostoSaida)
    If Len(TxtImpostoSaida) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtImpostoSaida: Mascara: TxtImpostoSaida = MascRet
        ImpostoSaiIcms = TxtImpostoSaida
        Calcular
    End If
End Sub
Private Sub TxtAjOutrosDebitos_GotFocus()
    TxtAjOutrosDebitos.SelStart = 0
    TxtAjOutrosDebitos.SelLength = Len(TxtAjOutrosDebitos)
    TxtAjOutrosDebitos.BackColor = &H80000016
End Sub
Private Sub TxtAjOutrosDebitos_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAjOutrosDebitos_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAjOutrosDebitos_LostFocus()
    TxtAjOutrosDebitos.BackColor = &H80000005
    TxtAjOutrosDebitos = MVal(TxtAjOutrosDebitos)
    If Len(TxtAjOutrosDebitos) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtAjOutrosDebitos: Mascara: TxtAjOutrosDebitos = MascRet
        ValorIcmsDifal = TxtAjOutrosDebitos
        Calcular
    End If
End Sub
Private Sub TxtImpostoEntrada_GotFocus()
    TxtImpostoEntrada.SelStart = 0
    TxtImpostoEntrada.SelLength = Len(TxtImpostoEntrada)
    TxtImpostoEntrada.BackColor = &H80000016
End Sub
Private Sub TxtImpostoEntrada_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtImpostoEntrada_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtImpostoEntrada_LostFocus()
    TxtImpostoEntrada.BackColor = &H80000005
    TxtImpostoEntrada = MVal(TxtImpostoEntrada)
    If Len(TxtImpostoEntrada) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtImpostoEntrada: Mascara: TxtImpostoEntrada = MascRet
        ImpostoEntIcms = TxtImpostoEntrada
        Calcular
    End If
End Sub
Private Sub TxtImpostoEntradaSimples_GotFocus()
    TxtImpostoEntradaSimples.SelStart = 0
    TxtImpostoEntradaSimples.SelLength = Len(TxtAjOutrosCreditos)
    TxtImpostoEntradaSimples.BackColor = &H80000016
End Sub
Private Sub TxtImpostoEntradaSimples_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtImpostoEntradaSimples_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtImpostoEntradaSimples_LostFocus()
    TxtImpostoEntradaSimples.BackColor = &H80000005
    TxtImpostoEntradaSimples = MVal(TxtImpostoEntradaSimples)
    If Len(TxtImpostoEntradaSimples) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtImpostoEntradaSimples: Mascara: TxtImpostoEntradaSimples = MascRet
        ImpostoEntSimplesIcms = TxtImpostoEntradaSimples
        Calcular
    End If
End Sub
Private Sub TxtFcpSaida_GotFocus()
    TxtFcpSaida.SelStart = 0
    TxtFcpSaida.SelLength = Len(TxtAjOutrosCreditos)
    TxtFcpSaida.BackColor = &H80000016
End Sub
Private Sub TxtFcpSaida_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFcpSaida_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFcpSaida_LostFocus()
    TxtFcpSaida.BackColor = &H80000005
    TxtFcpSaida = MVal(TxtFcpSaida)
    If Len(TxtFcpSaida) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtFcpSaida: Mascara: TxtFcpSaida = MascRet
        ImpostoEntSimplesIcms = TxtFcpSaida
        Calcular
    End If
End Sub
Private Sub TxtFcpEntrada_GotFocus()
    TxtFcpEntrada.SelStart = 0
    TxtFcpEntrada.SelLength = Len(TxtAjOutrosCreditos)
    TxtFcpEntrada.BackColor = &H80000016
End Sub
Private Sub TxtFcpEntrada_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFcpEntrada_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFcpEntrada_LostFocus()
    TxtFcpEntrada.BackColor = &H80000005
    TxtFcpEntrada = MVal(TxtFcpEntrada)
    If Len(TxtFcpEntrada) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtFcpEntrada: Mascara: TxtFcpEntrada = MascRet
        ImpostoEntSimplesIcms = TxtFcpEntrada
        Calcular
    End If
End Sub
Private Sub TxtOutCreditos_GotFocus()
    TxtOutCreditos.SelStart = 0
    TxtOutCreditos.SelLength = Len(TxtAjOutrosCreditos)
    TxtOutCreditos.BackColor = &H80000016
End Sub
Private Sub TxtOutCreditos_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOutCreditos_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOutCreditos_LostFocus()
    TxtOutCreditos.BackColor = &H80000005
    TxtOutCreditos = MVal(TxtOutCreditos)
    If Len(TxtOutCreditos) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtOutCreditos: Mascara: TxtOutCreditos = MascRet
        OutCreditos = TxtOutCreditos
        Calcular
    End If
End Sub
Private Sub TxtSaldoCredorAnt_GotFocus()
    TxtSaldoCredorAnt.SelStart = 0
    TxtSaldoCredorAnt.SelLength = Len(TxtSaldoCredorAnt)
    TxtSaldoCredorAnt.BackColor = &H80000016
End Sub
Private Sub TxtSaldoCredorAnt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSaldoCredorAnt_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSaldoCredorAnt_LostFocus()
    TxtSaldoCredorAnt.BackColor = &H80000005
    TxtSaldoCredorAnt = MVal(TxtSaldoCredorAnt)
    If Len(TxtSaldoCredorAnt) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSaldoCredorAnt: Mascara: TxtSaldoCredorAnt = MascRet
        Calcular
    End If
End Sub
Private Sub TxtSaldoDevedor_GotFocus()
    TxtSaldoDevedor.SelStart = 0
    TxtSaldoDevedor.SelLength = Len(TxtSaldoDevedor)
    TxtSaldoDevedor.BackColor = &H80000016
End Sub
Private Sub TxtSaldoDevedor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSaldoDevedor_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSaldoDevedor_LostFocus()
    TxtSaldoDevedor.BackColor = &H80000005
    TxtSaldoDevedor = MVal(TxtSaldoDevedor)
    If Len(TxtSaldoDevedor) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSaldoDevedor: Mascara: TxtSaldoDevedor = MascRet
        Calcular
    End If
End Sub
Private Sub TxtSaldoDevedorST_GotFocus()
    TxtSaldoDevedorST.SelStart = 0
    TxtSaldoDevedorST.SelLength = Len(TxtSaldoDevedorST)
    TxtSaldoDevedorST.BackColor = &H80000016
End Sub
Private Sub TxtSaldoDevedorST_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSaldoDevedorST_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSaldoDevedorST_LostFocus()
    TxtSaldoDevedorST.BackColor = &H80000005
    TxtSaldoDevedorST = MVal(TxtSaldoDevedorST)
    If Len(TxtSaldoDevedorST) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSaldoDevedorST: Mascara: TxtSaldoDevedorST = MascRet
    End If
End Sub
Private Sub TxtSdoCredor_GotFocus()
    TxtSdoCredor.SelStart = 0
    TxtSdoCredor.SelLength = Len(TxtSdoCredor)
    TxtSdoCredor.BackColor = &H80000016
End Sub
Private Sub TxtSdoCredor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSdoCredor_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSdoCredor_LostFocus()
    TxtSdoCredor.BackColor = &H80000005
    TxtSdoCredor = MVal(TxtSdoCredor)
    If Len(TxtSdoCredor) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSdoCredor: Mascara: TxtSdoCredor = MascRet
    End If
End Sub
Private Sub TxtSaldoCredorST_GotFocus()
    TxtSaldoCredorST.SelStart = 0
    TxtSaldoCredorST.SelLength = Len(TxtSaldoCredorST)
    TxtSaldoCredorST.BackColor = &H80000016
End Sub
Private Sub TxtSaldoCredorST_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSaldoCredorST_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSaldoCredorST_LostFocus()
    TxtSaldoCredorST.BackColor = &H80000005
    TxtSaldoCredorST = MVal(TxtSaldoCredorST)
    If Len(TxtSaldoCredorST) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSaldoCredorST: Mascara: TxtSaldoCredorST = MascRet
    End If
End Sub
Private Sub TxtPreEstimativa_GotFocus()
    TxtPreEstimativa.SelStart = 0
    TxtPreEstimativa.SelLength = Len(TxtPreEstimativa)
    TxtPreEstimativa.BackColor = &H80000016
End Sub
Private Sub TxtPreEstimativa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPreEstimativa_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPreEstimativa_LostFocus()
    TxtPreEstimativa.BackColor = &H80000005
    TxtPreEstimativa = MVal(TxtPreEstimativa)
    If Len(TxtPreEstimativa) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtPreEstimativa: Mascara: TxtPreEstimativa = MascRet
    End If
End Sub
Private Sub TxtImpostoRecolher_GotFocus()
    TxtImpostoRecolher.SelStart = 0
    TxtImpostoRecolher.SelLength = Len(TxtImpostoRecolher)
    TxtImpostoRecolher.BackColor = &H80000016
End Sub
Private Sub TxtImpostoRecolher_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtImpostoRecolher_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtImpostoRecolher_LostFocus()
    TxtImpostoRecolher.BackColor = &H80000005
    TxtImpostoRecolher = MVal(TxtImpostoRecolher)
    If Len(TxtImpostoRecolher) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtImpostoRecolher: Mascara: TxtImpostoRecolher = MascRet
    End If
End Sub
Private Sub TxtOutrosDebitos_GotFocus(Index As Integer)
    TxtOutrosDebitos(Index).SelStart = 0
    TxtOutrosDebitos(Index).SelLength = Len(TxtOutrosDebitos(Index))
    TxtOutrosDebitos(Index).BackColor = &H80000016
End Sub
Private Sub TxtOutrosDebitos_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOutrosDebitos_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOutrosDebitos_LostFocus(Index As Integer)
    TxtOutrosDebitos(Index).BackColor = &H80000005
    If Len(TxtOutrosDebitos(Index)) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtOutrosDebitos(Index): Mascara: TxtOutrosDebitos(Index) = MascRet
        Calcular
    End If
End Sub
Private Sub TxtNomeOutDebitos_GotFocus(Index As Integer)
    TxtNomeOutDebitos(Index).SelStart = 0
    TxtNomeOutDebitos(Index).SelLength = Len(TxtNomeOutDebitos(Index))
    TxtNomeOutDebitos(Index).BackColor = &H80000016
End Sub
Private Sub TxtNomeOutDebitos_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNomeOutDebitos_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        'If Index = 6 Then TabNavegacao.Tab = 1
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtNomeOutDebitos_LostFocus(Index As Integer)
    TxtNomeOutDebitos(Index).BackColor = &H80000005
End Sub
Private Sub TxtCodOutrosDebitos_GotFocus(Index As Integer)
    TxtCodOutrosDebitos(Index).SelStart = 0
    TxtCodOutrosDebitos(Index).SelLength = Len(TxtCodOutrosDebitos(Index))
    TxtCodOutrosDebitos(Index).BackColor = &H80000016
End Sub
Private Sub TxtCodOutrosDebitos_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        FocoPoint = True
        Set Foco = Me.TxtCodOutrosDebitos(Index)
        FrmGridLivCodGia.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodOutrosDebitos_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCodOutrosDebitos_LostFocus(Index As Integer)
    TxtCodOutrosDebitos(Index).BackColor = &H80000005
End Sub
Private Sub TxtDebitosEspeciais_GotFocus(Index As Integer)
    TxtDebitosEspeciais(Index).SelStart = 0
    TxtDebitosEspeciais(Index).SelLength = Len(TxtDebitosEspeciais(Index))
    TxtDebitosEspeciais(Index).BackColor = &H80000016
End Sub
Private Sub TxtDebitosEspeciais_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebitosEspeciais_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDebitosEspeciais_LostFocus(Index As Integer)
    TxtDebitosEspeciais(Index).BackColor = &H80000005
    If Len(TxtDebitosEspeciais(Index)) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtDebitosEspeciais(Index): Mascara: TxtDebitosEspeciais(Index) = MascRet
        Calcular
    End If
End Sub
Private Sub TxtNomeDebEsp_GotFocus(Index As Integer)
    TxtNomeDebEsp(Index).SelStart = 0
    TxtNomeDebEsp(Index).SelLength = Len(TxtNomeDebEsp(Index))
    TxtNomeDebEsp(Index).BackColor = &H80000016
End Sub
Private Sub TxtNomeDebEsp_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNomeDebEsp_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 6 Then TabNavegacao.Tab = 1
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtNomeDebEsp_LostFocus(Index As Integer)
    TxtNomeDebEsp(Index).BackColor = &H80000005
End Sub
Private Sub TxtCodDebitosEsp_GotFocus(Index As Integer)
    TxtCodDebitosEsp(Index).SelStart = 0
    TxtCodDebitosEsp(Index).SelLength = Len(TxtCodDebitosEsp(Index))
    TxtCodDebitosEsp(Index).BackColor = &H80000016
End Sub
Private Sub TxtCodDebitosEsp_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        FocoPoint = True
        Set Foco = Me.TxtCodDebitosEsp(Index)
        FrmGridLivCodGia.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodDebitosEsp_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCodDebitosEsp_LostFocus(Index As Integer)
    TxtCodDebitosEsp(Index).BackColor = &H80000005
End Sub
Private Sub TxtDeducao_GotFocus(Index As Integer)
    TxtDeducao(Index).SelStart = 0
    TxtDeducao(Index).SelLength = Len(TxtDeducao(Index))
    TxtDeducao(Index).BackColor = &H80000016
End Sub
Private Sub TxtDeducao_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDeducao_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDeducao_LostFocus(Index As Integer)
    TxtDeducao(Index).BackColor = &H80000005
    If Len(TxtDeducao(Index)) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtDeducao(Index): Mascara: TxtDeducao(Index) = MascRet
        Calcular
    End If
End Sub
Private Sub TxtNomeDeducao_GotFocus(Index As Integer)
    TxtNomeDeducao(Index).SelStart = 0
    TxtNomeDeducao(Index).SelLength = Len(TxtNomeDeducao(Index))
    TxtNomeDeducao(Index).BackColor = &H80000016
End Sub
Private Sub TxtNomeDeducao_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNomeDeducao_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 6 Then TabNavegacao.Tab = 1
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtNomeDeducao_LostFocus(Index As Integer)
    TxtNomeDeducao(Index).BackColor = &H80000005
End Sub
Private Sub TxtCodDeducao_GotFocus(Index As Integer)
    TxtCodDeducao(Index).SelStart = 0
    TxtCodDeducao(Index).SelLength = Len(TxtCodDeducao(Index))
    TxtCodDeducao(Index).BackColor = &H80000016
End Sub
Private Sub TxtCodDeducao_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        FocoPoint = True
        Set Foco = Me.TxtCodDeducao(Index)
        FrmGridLivCodGia.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodDeducao_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCodDeducao_LostFocus(Index As Integer)
    TxtCodDeducao(Index).BackColor = &H80000005
End Sub
Private Sub TxtEstornoDebitos_GotFocus(Index As Integer)
    TxtEstornoDebitos(Index).SelStart = 0
    TxtEstornoDebitos(Index).SelLength = Len(TxtEstornoDebitos(Index))
    TxtEstornoDebitos(Index).BackColor = &H80000016
End Sub
Private Sub TxtEstornoDebitos_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then
        'If Index = 1 Then TabNavegacao.Tab = 2
        Sendkeys "+{TAB}"
    End If
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEstornoDebitos_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEstornoDebitos_LostFocus(Index As Integer)
    TxtEstornoDebitos(Index).BackColor = &H80000005
    If Len(TxtEstornoDebitos(Index)) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtEstornoDebitos(Index): Mascara: TxtEstornoDebitos(Index) = MascRet
        Calcular
    End If
End Sub
Private Sub TxtNomeEstDebitos_GotFocus(Index As Integer)
    TxtNomeEstDebitos(Index).SelStart = 0
    TxtNomeEstDebitos(Index).SelLength = Len(TxtNomeEstDebitos(Index))
    TxtNomeEstDebitos(Index).BackColor = &H80000016
End Sub
Private Sub TxtNomeEstDebitos_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then
        If Index = 1 Then TabNavegacao.Tab = 1
        Sendkeys "+{TAB}"
    End If
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNomeEstDebitos_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtNomeEstDebitos_LostFocus(Index As Integer)
    TxtNomeEstDebitos(Index).BackColor = &H80000005
End Sub
Private Sub TxtCodEstornoCreditos_GotFocus(Index As Integer)
    TxtCodEstornoCreditos(Index).SelStart = 0
    TxtCodEstornoCreditos(Index).SelLength = Len(TxtCodEstornoCreditos(Index))
    TxtCodEstornoCreditos(Index).BackColor = &H80000016
End Sub
Private Sub TxtCodEstornoCreditos_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        FocoPoint = True
        Set Foco = Me.TxtCodEstornoCreditos(Index)
        FrmGridLivCodGia.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodEstornoCreditos_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCodEstornoCreditos_LostFocus(Index As Integer)
    TxtCodEstornoCreditos(Index).BackColor = &H80000005
End Sub
Private Sub TxtOutrosCreditos_GotFocus(Index As Integer)
    TxtOutrosCreditos(Index).SelStart = 0
    TxtOutrosCreditos(Index).SelLength = Len(TxtOutrosCreditos(Index))
    TxtOutrosCreditos(Index).BackColor = &H80000016
End Sub
Private Sub TxtOutrosCreditos_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    'If KeyCode = vbKeyUp Then TabNavegacao.Tab = 1: SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOutrosCreditos_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOutrosCreditos_LostFocus(Index As Integer)
    TxtOutrosCreditos(Index).BackColor = &H80000005
    If Len(TxtOutrosCreditos(Index)) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtOutrosCreditos(Index): Mascara: TxtOutrosCreditos(Index) = MascRet
        Calcular
    End If
End Sub
Private Sub TxtNomeOutCreditos_GotFocus(Index As Integer)
    TxtNomeOutCreditos(Index).SelStart = 0
    TxtNomeOutCreditos(Index).SelLength = Len(TxtNomeOutCreditos(Index))
    TxtNomeOutCreditos(Index).BackColor = &H80000016
End Sub
Private Sub TxtNomeOutCreditos_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then TabNavegacao.Tab = 3: Sendkeys "{TAB}"
End Sub
Private Sub TxtNomeOutCreditos_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 6 Then TabNavegacao.Tab = 3
        Sendkeys "{TAB}": Exit Sub
    End If
End Sub
Private Sub TxtNomeOutCreditos_LostFocus(Index As Integer)
    TxtNomeOutCreditos(Index).BackColor = &H80000005
End Sub
Private Sub TxtCodOutrosCreditos_GotFocus(Index As Integer)
    TxtCodOutrosCreditos(Index).SelStart = 0
    TxtCodOutrosCreditos(Index).SelLength = Len(TxtCodOutrosCreditos(Index))
    TxtCodOutrosCreditos(Index).BackColor = &H80000016
End Sub
Private Sub TxtCodOutrosCreditos_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        FocoPoint = True
        Set Foco = Me.TxtCodOutrosCreditos(Index)
        FrmGridLivCodGia.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodOutrosCreditos_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCodOutrosCreditos_LostFocus(Index As Integer)
    TxtCodOutrosCreditos(Index).BackColor = &H80000005
End Sub
Private Sub TxtEstornoCreditos_GotFocus(Index As Integer)
    TxtEstornoCreditos(Index).SelStart = 0
    TxtEstornoCreditos(Index).SelLength = Len(TxtEstornoCreditos(Index))
    TxtEstornoCreditos(Index).BackColor = &H80000016
End Sub
Private Sub TxtEstornoCreditos_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then
        'If Index = 1 Then TabNavegacao.Tab = 0
        Sendkeys "+{TAB}"
    End If
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEstornoCreditos_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEstornoCreditos_LostFocus(Index As Integer)
    TxtEstornoCreditos(Index).BackColor = &H80000005
    If Len(TxtEstornoCreditos(Index)) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtEstornoCreditos(Index): Mascara: TxtEstornoCreditos(Index) = MascRet
        Calcular
    End If
End Sub
Private Sub TxtNomeEstCreditos_GotFocus(Index As Integer)
    TxtNomeEstCreditos(Index).SelStart = 0
    TxtNomeEstCreditos(Index).SelLength = Len(TxtNomeEstCreditos(Index))
    TxtNomeEstCreditos(Index).BackColor = &H80000016
End Sub
Private Sub TxtNomeEstCreditos_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then TabNavegacao.Tab = 2: Sendkeys "{TAB}"
End Sub
Private Sub TxtNomeEstCreditos_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNomeEstCreditos_LostFocus(Index As Integer)
    TxtNomeEstCreditos(Index).BackColor = &H80000005
End Sub
Private Sub TxtCodEstornoDebitos_GotFocus(Index As Integer)
    TxtCodEstornoDebitos(Index).SelStart = 0
    TxtCodEstornoDebitos(Index).SelLength = Len(TxtCodEstornoDebitos(Index))
    TxtCodEstornoDebitos(Index).BackColor = &H80000016
End Sub
Private Sub TxtCodEstornoDebitos_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        FocoPoint = True
        Set Foco = Me.TxtCodEstornoDebitos(Index)
        FrmGridLivCodGia.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodEstornoDebitos_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCodEstornoDebitos_LostFocus(Index As Integer)
    TxtCodEstornoDebitos(Index).BackColor = &H80000005
End Sub
Private Sub Calcular()
    Dim Resultado  As Double
    '*************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*************************************************************************************************************************
   'If EmpresaUF = "RJ" Then
        SQL = " SELECT COUNT(*)" + Chr(13)
        SQL = SQL + " FROM  LivCodApuracaoVrTmp" + Chr(13)
        SQL = SQL + " WHERE Codigo IN ('RJ050008','RO050010')" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) = 0 Then
            '*****************************************************************************************************************
            SQL = " SELECT SUM(NVL(A.Fcp,0)) AS Fcp" + Chr(13)
            SQL = SQL + " FROM  (" + Chr(13)
            SQL = SQL + "        SELECT" + Chr(13)
            SQL = SQL + "        SUM(NVL(I.Fecp,0)) AS Fcp" + Chr(13)
            SQL = SQL + "        FROM   VendaPedido V,VendaPedidoItem I" + Chr(13)
            SQL = SQL + "        WHERE V.Registro = I.Registro" + Chr(13)
            SQL = SQL + "        AND V.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + "        AND V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "        AND NVL(I.Fecp,0) > 0" + Chr(13)
            SQL = SQL + "        AND V.SituacaoDocFiscal NOT IN ('02', '04', '05')" + Chr(13)
            SQL = SQL + "        AND V.Tipomovimento in (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
            SQL = SQL + "        UNION ALL" + Chr(13)
            SQL = SQL + "        SELECT" + Chr(13)
            SQL = SQL + "        SUM(NVL (I.Valor_Fcp,0)) AS Fcp" + Chr(13)
            SQL = SQL + "        FROM  VendaEcf V,VendaEcfCupomItem I, VendaEcfCupom C" + Chr(13)
            SQL = SQL + "        WHERE V.Registro = I.Registro" + Chr(13)
            SQL = SQL + "        AND I.Registro = C.Registro" + Chr(13)
            SQL = SQL + "        AND I.Cupom = C.Cupom" + Chr(13)
            SQL = SQL + "        AND V.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + "        AND V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "        AND NVL(I.Valor_Fcp,0) > 0" + Chr(13)
            SQL = SQL + "        AND C.Situacao = '00'" + Chr(13)
            SQL = SQL + "       ) A" + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            FcpSaida = MVal(TblCons("Fcp"))
            Set TblCons = Nothing
            '*****************************************************************************************************************
            SQL = " SELECT SUM(NVL(A.Fcp,0)) AS Fcp" + Chr(13)
            SQL = SQL + " FROM  (" + Chr(13)
            SQL = SQL + "        SELECT" + Chr(13)
            SQL = SQL + "        SUM(-NVL(I.Fecp,0)) AS Fcp" + Chr(13)
            SQL = SQL + "        FROM  EstGems G,EstGemsItem I" + Chr(13)
            SQL = SQL + "        WHERE G.Registro = I.Registro" + Chr(13)
            SQL = SQL + "        AND G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + "        AND G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "        AND NVL(I.Fecp,0) > 0" + Chr(13)
            SQL = SQL + "        AND G.Tipomovimento in (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
            SQL = SQL + "       ) A" + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            FcpEntrada = -MVal(TblCons("Fcp"))
            Set TblCons = Nothing
            '*****************************************************************************************************************
            LblFcpSaidaZero = MFormat(FcpSaida, "999999999999#,##")
            LblFcpEntradaZero = MFormat(FcpEntrada, "999999999999#,##")
            '*****************************************************************************************************************
            LblFcpSaidaZero.Visible = True
            LblFcpEntradaZero.Visible = True
            TxtFcpSaida.Visible = False
            TxtFcpEntrada.Visible = False
            '*****************************************************************************************************************
            FcpSaidaBase = FcpSaida
            FcpEntradaBase = FcpEntrada
            '*****************************************************************************************************************
            FcpSaida = 0
            FcpEntrada = 0
            '*****************************************************************************************************************
            LblImpostoSaida_1.Visible = True
            LblImpostoSaida.Visible = True
            LblImpostoEntrada_1.Visible = True
            LblImpostoEntrada.Visible = True
            LblImpostoSaida_0 = "Imp.Saídas+Fcp :": DoEvents
            LblImpostoEntrada_0 = "Imp.Entradas+Fcp :": DoEvents
            LblImpostoSaida_1 = "Imp.Saídas-Fcp :": DoEvents
            LblImpostoEntrada_1 = "Imp.Entradas-Fcp :": DoEvents
        Else
           '*****************************************************************************************************************
            SQL = " SELECT SUM(NVL(A.Fcp,0)) AS Fcp" + Chr(13)
            SQL = SQL + " FROM  (" + Chr(13)
            SQL = SQL + "        SELECT" + Chr(13)
            SQL = SQL + "        SUM(NVL(I.Fecp,0)) AS Fcp" + Chr(13)
            SQL = SQL + "        FROM   VendaPedido V,VendaPedidoItem I" + Chr(13)
            SQL = SQL + "        WHERE V.Registro = I.Registro" + Chr(13)
            SQL = SQL + "        AND V.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + "        AND V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "        AND NVL(I.Fecp,0) > 0" + Chr(13)
            SQL = SQL + "        AND V.SituacaoDocFiscal NOT IN ('02', '04', '05')" + Chr(13)
            SQL = SQL + "        AND V.Tipomovimento in (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
            SQL = SQL + "        UNION ALL" + Chr(13)
            SQL = SQL + "        SELECT" + Chr(13)
            SQL = SQL + "        SUM(NVL (I.Valor_Fcp,0)) AS Fcp" + Chr(13)
            SQL = SQL + "        FROM  VendaEcf V,VendaEcfCupomItem I, VendaEcfCupom C" + Chr(13)
            SQL = SQL + "        WHERE V.Registro = I.Registro" + Chr(13)
            SQL = SQL + "        AND I.Registro = C.Registro" + Chr(13)
            SQL = SQL + "        AND I.Cupom = C.Cupom" + Chr(13)
            SQL = SQL + "        AND V.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + "        AND V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "        AND NVL(I.Valor_Fcp,0) > 0" + Chr(13)
            SQL = SQL + "        AND C.Situacao = '00'" + Chr(13)
            If EmpresaUF = "RO" Then
                SQL = SQL + "        UNION ALL" + Chr(13)
                SQL = SQL + " SELECT SUM(Fcp) AS Fcp" + Chr(13)
                SQL = SQL + " FROM  (" + Chr(13)
                SQL = SQL + "        SELECT" + Chr(13)
                SQL = SQL + "        SUM(ROUND(I.Total * .02,2)) AS Fcp" + Chr(13)
                SQL = SQL + "        FROM  EstGems G,EstGemsItem I" + Chr(13)
                SQL = SQL + "        WHERE G.Registro = I.Registro" + Chr(13)
                SQL = SQL + "        AND G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                SQL = SQL + "        AND G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "        AND G.Tipomovimento in (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
                SQL = SQL + "        AND SUBSTR(G.Cfop,1,1) = '2'" + Chr(13)
                SQL = SQL + "        AND I.Produto IN (SELECT Codigo FROM CadProduto WHERE IncideFcp = '1')" + Chr(13)
                SQL = SQL + "       )" + Chr(13)
            End If
            SQL = SQL + "       ) A" + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            FcpSaida = MVal(TblCons("Fcp"))
            Set TblCons = Nothing
            '*****************************************************************************************************************
            SQL = " SELECT SUM(NVL(A.Fcp,0)) AS Fcp" + Chr(13)
            SQL = SQL + " FROM  (" + Chr(13)
            SQL = SQL + "        SELECT" + Chr(13)
            SQL = SQL + "        SUM(-NVL(I.Fecp,0)) AS Fcp" + Chr(13)
            SQL = SQL + "        FROM  EstGems G,EstGemsItem I" + Chr(13)
            SQL = SQL + "        WHERE G.Registro = I.Registro" + Chr(13)
            SQL = SQL + "        AND G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + "        AND G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "        AND NVL(I.Fecp,0) > 0" + Chr(13)
            SQL = SQL + "        AND G.Tipomovimento in (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
            SQL = SQL + "       ) A" + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            FcpEntrada = -MVal(TblCons("Fcp"))
            Set TblCons = Nothing
            '*****************************************************************************************************************
            FcpSaidaBase = 0
            FcpEntradaBase = 0
            '*****************************************************************************************************************
            LblFcpSaidaZero.Visible = False
            LblFcpEntradaZero.Visible = False
            TxtFcpSaida.Visible = True
            TxtFcpEntrada.Visible = True
            '*****************************************************************************************************************
            LblImpostoSaida_1.Visible = True
            LblImpostoSaida.Visible = True
            LblImpostoEntrada_1.Visible = True
            LblImpostoEntrada.Visible = True
            '*****************************************************************************************************************
            LblImpostoSaida_0 = "Imp.Saídas-Fcp :"
            LblImpostoEntrada_0 = "Imp.Entradas-Fcp :"
           '*****************************************************************************************************************
        End If
        Set TblCons = Nothing
   'Else
   '    FcpSaida = 0
   '    FcpEntrada = 0
   'End If
    '*************************************************************************************************************************
    TxtFcpSaida = MFormat(FcpSaida, "999999999999#,##")
    TxtFcpEntrada = MFormat(FcpEntrada, "999999999999#,##")
    '*************************************************************************************************************************
    LblImpostoSaida = MFormat(ImpostoSaiIcms + FcpSaida, "999999999999#,##")
    LblImpostoEntrada = MFormat(ImpostoEntIcms - FcpEntradaBase - ImpostoEntSimplesIcms, "999999999999#,##")
    '*************************************************************************************************************************
    TxtImpostoSaida = MFormat(ImpostoSaiIcms + FcpSaidaBase, "999999999999#,##")
    TxtImpostoEntrada = MFormat(ImpostoEntIcms - ImpostoEntSimplesIcms, "999999999999#,##")
    '*************************************************************************************************************************
    '************************************** DARLAN PEDIU PARA INVERTER *******************************************************
    '*************************************************************************************************************************
    
    
    
  ' LblImpostoEntrada = MFormat(ImpostoEntIcms + FcpEntradaBase - ImpostoEntSimplesIcms, "999999999999#,##")
    
  ' TxtImpostoEntrada = MFormat(ImpostoEntIcms + FcpEntrada - ImpostoEntSimplesIcms, "999999999999#,##")
   
    
   
   
    '*************************************************************************************************************************
    TxtAjOutrosDebitos = MFormat(ValorIcmsDifal, "999999999999#,##")
    TxtAjOutrosCreditos = MFormat(AjOutrosCreditos, "999999999999#,##")
    TxtImpostoEntradaSimples = MFormat(ImpostoEntSimplesIcms, "999999999999#,##")
   'Resultado = Round((ImpostoSaiIcms + FcpSaida) + ValorIcmsDifal - (ImpostoEntIcms + FcpEntrada) - AjOutrosCreditos, 2)
   
    Resultado = Round(MVal(TxtImpostoSaida) + ValorIcmsDifal - MVal(TxtImpostoEntrada) - AjOutrosCreditos, 2)
   
   
    OutrosDebitos = 0: For A = 1 To 6: OutrosDebitos = OutrosDebitos + MVal(TxtOutrosDebitos(A)): Next A
    LblTotOutrosDebitos = "Outros Débitos:" + MFormat(OutrosDebitos, "999999999999#,##")
    EstornoCreditos = 0: For A = 1 To 6: EstornoCreditos = EstornoCreditos + MVal(TxtEstornoCreditos(A)): Next A
    LblTotEstornoCreditos = "Estorno de Créditos:" + MFormat(EstornoCreditos, "999999999999#,##")
    OutrosCreditos = 0: For A = 1 To 6: OutrosCreditos = OutrosCreditos + MVal(TxtOutrosCreditos(A)): Next A
    LblOutrosCreditos = "Outros Créditos:" + MFormat(OutrosCreditos, "999999999999#,##")
    EstornoDebitos = 0: For A = 1 To 6: EstornoDebitos = EstornoDebitos + MVal(TxtEstornoDebitos(A)): Next A
    LblEstornoCredito = "Estorno de Débitos:" + MFormat(EstornoDebitos, "999999999999#,##")
    DebitosEspeciais = 0: For A = 1 To 6: DebitosEspeciais = DebitosEspeciais + MVal(TxtDebitosEspeciais(A)): Next A
    LblDebitosEspeciais = "Débitos Especiais:" + MFormat(DebitosEspeciais, "999999999999#,##")
    Deducao = 0: For A = 1 To 6: Deducao = Deducao + MVal(TxtDeducao(A)): Next A
    LblDeducao = "Deduções:" + MFormat(Deducao, "999999999999#,##")
    Resultado = Round(Resultado + (OutrosDebitos - OutrosCreditos) + (EstornoCreditos - EstornoDebitos) - (Deducao) - MVal(TxtSaldoCredorAnt) - MVal(TxtImpostoEntradaSimples), 2)
    TxtOutCreditos = MFormat(OutrosCreditos, "999999999999#,##")
    
    If Resultado > 0 Then
        TxtSaldoDevedor = Abs(Resultado)
        TxtImpostoRecolher = Abs(Resultado)
        TxtSaldoCredor = "0"
    Else
        TxtSaldoDevedor = "0"
        TxtImpostoRecolher = "0"
        TxtSaldoCredor = Abs(Resultado)
    End If
    MascTip = "999999999999#,##": MascCpo = TxtSaldoDevedor: Mascara: TxtSaldoDevedor = MascRet
    MascTip = "999999999999#,##": MascCpo = TxtImpostoRecolher: Mascara: TxtImpostoRecolher = MascRet
    MascTip = "999999999999#,##": MascCpo = TxtSaldoCredor: Mascara: TxtSaldoCredor = MascRet
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub TxtUltPagina_GotFocus()
    TxtUltPagina.SelStart = 0
    TxtUltPagina.SelLength = Len(TxtUltPagina)
End Sub
Private Sub TxtUltPagina_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtUltPagina_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub CmdSpedOk_Click()
    TabNavegacao.Tab = 0
    FraSped.Visible = False
    CmdP9.Visible = True
    Gravar_Tabela
End Sub
Private Sub CmdSpedRel_Click()
    Gravar_Tabela
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '****************************************************************************************************************************
    SQL = " DROP TABLE T" + UsuarioCodigo + "_LivCodApuracaoVrRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE T" + UsuarioCodigo + "_LivCodApuracaoVrRel AS " + Chr(13)
    SQL = SQL + " SELECT * FROM LivCodApuracaoVr" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = "LivCodApuracaoVr.rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivCodApuracaoVr.rpt") Then Sql_LivCodApuracaoVr
    '****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivCodApuracaoVr()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "         LivCodApuracao.Codigo," + Chr(13)
    SQL = SQL + "         LivCodApuracao.Nome," + Chr(13)
    SQL = SQL + "         LivCodApuracao.Status," + Chr(13)
    SQL = SQL + "         LivCodApuracao.Observacao," + Chr(13)
    SQL = SQL + "         LivCodApuracaoVrRel.Empresa," + Chr(13)
    SQL = SQL + "         LivCodApuracaoVrRel.MesAno," + Chr(13)
    SQL = SQL + "         LivCodApuracaoVrRel.Tipo," + Chr(13)
    SQL = SQL + "         LivCodApuracaoVrRel.Valor," + Chr(13)
    SQL = SQL + "         LivCodApuracaoVrRel.Sequencia," + Chr(13)
    SQL = SQL + "         CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "         CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "         CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "         CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "         CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "         CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "         CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "         CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "         CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "         CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".LivCodApuracao LivCodApuracao," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivCodApuracaoVrRel LivCodApuracaoVrRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivCodApuracao.Codigo = LivCodApuracaoVrRel.Codigo" + Chr(13)
    SQL = SQL + " AND   LivCodApuracaoVrRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY LivCodApuracao.Codigo Asc" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub CmdSpedCancel_Click()
    Msg = MsgBox("Deseja realmente SAIR sem Gravar as Alterações feitas ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
    If Msg = vbYes Then
        FraSped.Visible = False
        CmdP9.Visible = True
    End If
End Sub
Private Sub PosicionarGrid()
'******************* Item **********************************
    PosL = 400
    ScrollItem.Min = 0
    ScrollItem.Value = 0
    ScrollItem.Max = 0
    For A = 0 To 5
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
    FraItemBotao.Left = 680
    FraItemBotao.Top = 2300
    FraItemBotao.Height = 400
    FraItemBotao.Width = 3615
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

    '****************************************************************************************************************************
    '********************************************* E115 *************************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollE115.Min = 0
    ScrollE115.Value = 0
    ScrollE115.Max = 0
    For A = 0 To 3
        TxtGridE115(A).Alignment = DBGridE115.Columns(A).Alignment
        TxtGridE115(A).Top = 0
        TxtGridE115(A).Left = PosL
        TxtGridE115(A).Width = DBGridE115.Columns(A).Width
        ScrollE115.Max = ScrollE115.Max + DBGridE115.Columns(A).Width
        PosL = PosL + DBGridE115.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraE115Principal.Caption = ""
    FraE115.Caption = ""
    FraE115Base.Caption = ""
    FraE115Navega.Caption = ""
    FraE115Dados.Caption = ""
    FraE115Base.BorderStyle = 0
    FraE115Navega.BorderStyle = 0
    FraE115Dados.BorderStyle = 0
    FraE115Botao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridE115.Left = 100
    DBGridE115.Top = 50
    DBGridE115.Height = 1500
    DBGridE115.Width = PosL
    '****************************************************************************************************************************
    FraE115.Left = 100
    FraE115.Top = 150
    FraE115.Height = 2800
    FraE115.Width = 10300
    '****************************************************************************************************************************
    FraE115Base.Left = 700
    FraE115Base.Top = 120
    FraE115Base.Height = 2100
    FraE115Base.Width = PosL + 100
    '****************************************************************************************************************************
    FraE115Navega.Left = 0
    FraE115Navega.Top = 0
    FraE115Navega.Height = 1550
    FraE115Navega.Width = PosL + 200
    '****************************************************************************************************************************
    FraE115Dados.Left = 0
    FraE115Dados.Top = 1600
    FraE115Dados.Height = 500
    FraE115Dados.Width = PosL + 200
    '****************************************************************************************************************************
    FraE115Botao.Left = 1000
    FraE115Botao.Top = 2300
    FraE115Botao.Height = 400
    FraE115Botao.Width = 1300
    '****************************************************************************************************************************
    CmdE115First.Left = 100
    CmdE115First.Top = 500
    CmdE115First.Height = 300
    CmdE115First.Width = 300
    '****************************************************************************************************************************
    CmdE115Previous.Left = 100
    CmdE115Previous.Top = 800
    CmdE115Previous.Height = 300
    CmdE115Previous.Width = 300
    '****************************************************************************************************************************
    CmdE115Next.Left = 100
    CmdE115Next.Top = 1100
    CmdE115Next.Height = 300
    CmdE115Next.Width = 300
    '****************************************************************************************************************************
    CmdE115Last.Left = 100
    CmdE115Last.Top = 1400
    CmdE115Last.Height = 300
    CmdE115Last.Width = 300
    '****************************************************************************************************************************
    CmdE115Scroll.Left = 500
    '****************************************************************************************************************************
    SQL = "SELECT Cep FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        CEP = TblCons(0)
        Set TblCons = Nothing
        SQL = "SELECT UF FROM Cep WHERE Codigo = " + MSqlStr(CEP)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) <> "RJ" Then
            LblGiaRJ1.Visible = False
            LblGiaRJ2.Visible = False
            LblGiaRJ3.Visible = False
            LblGiaRJ4.Visible = False
            LblGiaRJ5.Visible = False
            LblGiaRJ6.Visible = False
            For A = 1 To 6
                TxtCodOutrosDebitos(A).Visible = False
                TxtCodEstornoCreditos(A).Visible = False
                TxtCodOutrosCreditos(A).Visible = False
                TxtCodEstornoDebitos(A).Visible = False
                TxtCodDebitosEsp(A).Visible = False
                TxtCodDeducao(A).Visible = False
                
                TxtNomeOutDebitos(A).Width = 5500
                TxtNomeEstCreditos(A).Width = 5500
                TxtNomeOutCreditos(A).Width = 5500
                TxtNomeEstDebitos(A).Width = 5500
                TxtNomeDebEsp(A).Width = 5500
                TxtNomeDeducao(A).Width = 5500
            Next A
        End If
    End If
    Set TblCons = Nothing
    TabNavegacao.Tab = 0
'***********************************************************
   If EmpresaUF = "RN" Or EmpresaUF = "PA" Or EmpresaUF = "MS" Or EmpresaUF = "ES" Or EmpresaUF = "AM" Or EmpresaUF = "RO" Or EmpresaUF = "RS" Or EmpresaUF = "RJ" Or EmpresaUF = "AL" Or EmpresaUF = "GO" Or EmpresaUF = "MA" Or EmpresaUF = "MG" Or EmpresaUF = "PB" Or EmpresaUF = "PR" Or EmpresaUF = "SC" Or EmpresaUF = "SE" Then
      CmdItem(4).Visible = True
   Else
      CmdItem(4).Visible = False
   End If
End Sub
Private Sub ScrollItem_Change()
'******************* Item **********************************
    FraItemNavega.Left = -ScrollItem.Value
    FraItemDados.Left = -ScrollItem.Value
End Sub
Private Sub ScrollE115_Change()
    '****************************************************************************************************************************
    '********************************************* E115 *************************************************************************
    '****************************************************************************************************************************
    FraE115Navega.Left = -ScrollE115.Value
    FraE115Dados.Left = -ScrollE115.Value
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
    If KeyAscii = 13 Then CmdItem(Index).SetFocus
End Sub
Private Sub CmdItem_Click(Index As Integer)
    If ColunaItemSel = "" Then ColunaItemSel = "Codigo"
    '---------------------------------------------------------
    If Index = 6 Then
       Carrega_Gnre_GO
       Exit Sub
    End If
    '---------------------------------------------------------
    If Index = 7 Then
       Carrega_FecoEp_RO
       Exit Sub
    End If
    '---------------------------------------------------------
    If Index = 8 Then
       Carrega_EstornoDebito_RO
       Exit Sub
    End If
    '---------------------------------------------------------
    If Index = 10 Then
       Carrega_EnergiaEletrica_RO
       Exit Sub
    End If
    '---------------------------------------------------------
    If Index = 11 Then
       Carrega_CreditoCiap_RO
       Exit Sub
    End If
    '---------------------------------------------------------
    If Index = 12 Then
       Carrega_EstornoDebito_RS
       Exit Sub
    End If
    '---------------------------------------------------------
    If Index = 4 Then
       For A = 0 To 5
           TxtGridItem(A) = ""
       Next A
       Msg = MsgBox("Deseja Buscar Agora os Registros de Observações Fiscais ???", vbQuestion + vbYesNo, "Atenção!")
       If Msg = vbYes Then BuscarObsFiscais
       Exit Sub
    End If
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " LivCodApuracaoVrTmp.Sequencia " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " LivCodApuracaoVrTmp.Codigo As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " LivCodApuracao.Nome As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " LivCodApuracaoVrTmp.Tipo As " + DBGridItem.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " LivCodApuracaoVrTmp.Valor As " + DBGridItem.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " LivCodApuracaoVrTmp.Observacao As " + DBGridItem.Columns(5).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " LivCodApuracaoVrTmp" + " ,"
        SQL = SQL + " LivCodApuracao" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " LivCodApuracaoVrTmp.Codigo = LivCodApuracao.Codigo " + Chr(13)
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
            SQL = SQL + " ORDER BY " + ColClass + ",LivCodApuracaoVrTmp.Codigo"
        Else
            SQL = SQL + " ORDER BY LivCodApuracaoVrTmp.Sequencia"
        End If
        '---------------------------------------------------------
        On Error Resume Next
        TblGridLivCodApuracaoVr.Close
        On Error GoTo 0
        TblGridLivCodApuracaoVr.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridItem.DataSource = TblGridLivCodApuracaoVr
        If Not (TblGridLivCodApuracaoVr.EOF) Then TblGridLivCodApuracaoVr.MoveFirst
        '---------------------------------------------------------
        CmdItemDisp
        '---------------------------------------------------------
        Exit Sub
    End If
    If TxtGridItem(0) = "" Then
        TxtGridItem(0).SetFocus
        Exit Sub
    End If
    '-----------------------------------------
    If TxtGridItem(0).Text = "" Then TxtGridItem(0).SetFocus: Exit Sub
    If TxtGridItem(1).Text = "" Then TxtGridItem(1).SetFocus: Exit Sub
    If TxtGridItem(2).Text = "" Then TxtGridItem(2).SetFocus: Exit Sub
    If TxtGridItem(3).Text = "" Then TxtGridItem(3).SetFocus: Exit Sub
    If TxtGridItem(4).Text = "" Then TxtGridItem(4).SetFocus: Exit Sub
    '---------------- GRAVAR -----------------
    SQL = "DELETE LivCodApuracaoVrTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Sequencia = " + MSqlStr(TxtGridItem(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Or Index = 3 Then
        If TxtGridItem(5) = "" Then
            MsgBox "Insira uma Observação ", vbInformation, Atenção
            TxtGridItem(5).SetFocus
            Exit Sub
        Else
            SQL = "INSERT INTO LivCodApuracaoVrTmp (" + Chr(13)
            SQL = SQL + "Empresa" + ", " + Chr(13)
            SQL = SQL + "MesAno" + ", " + Chr(13)
            SQL = SQL + "Sequencia" + ", " + Chr(13)
            SQL = SQL + "Codigo" + ", " + Chr(13)
            SQL = SQL + "Tipo" + ", " + Chr(13)
            SQL = SQL + "Valor" + ", " + Chr(13)
            SQL = SQL + "Observacao" + ") " + Chr(13)
            SQL = SQL + "VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
            SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ", " + Chr(13)
            SQL = SQL + MSqlStr(TxtGridItem(0)) + ", " + Chr(13)
            SQL = SQL + MSqlStr(TxtGridItem(1)) + ", " + Chr(13)
            SQL = SQL + MSqlStr(TxtGridItem(3)) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtGridItem(4)) + ", " + Chr(13)
            SQL = SQL + MSqlStr(TxtGridItem(5)) + ") " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
    End If
    '---------------------------------------------------------
    DisplayItem
    '---------------------------------------------------------
    E112OK = False
    '---------------------------------------------------------
    SQL = " SELECT * FROM LivCodApuracaoVrE112" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Codigo = " + MSqlStr(TxtGridItem(0))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
      E112OK = True
    End If
    Set TblCons = Nothing
    '---------------------------------------------------------
    If Index = 3 Or E112OK = True Then
        TxtDocumento = ""
        TxtProcesso = ""
        TxtOrigem = ""
        TxtDescricao = ""
        TxtComplemento = ""
        TxtParticipante = ""
        TxtModelo = ""
        TxtSerie = ""
        TxtSubserie = ""
        TxtDocumentoFiscal = ""
        TxtChaveDoc = ""
        TxtData = ""
        TxtItem = ""
        TxtValor = ""
        LblParticipanteDescricao = ""
        LblItemDescricao = ""
        Codigo = TxtGridItem(0)
        LblE112 = "Empresa:" + TblWorkEmp("Empresa") + " MesAno:" + Format(TblWorkEmp("Data"), "MMYY") + " Código:" + Codigo
        SQL = " SELECT * FROM LivCodApuracaoVrE112" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        SQL = SQL + " AND   Codigo = " + MSqlStr(Codigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
           TxtDocumento = MNull(TblCons("Documento"))
           TxtProcesso = MNull(TblCons("Processo"))
           TxtOrigem = MNull(TblCons("Origem"))
           TxtDescricao = MNull(TblCons("Descricao"))
           TxtComplemento = MNull(TblCons("Complemento"))
        End If
        Set TblCons = Nothing
        SQL = " SELECT * FROM LivCodApuracaoVrE113" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        SQL = SQL + " AND   Codigo = " + MSqlStr(Codigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
           TxtParticipante = MNull(TblCons("Participante"))
           TxtModelo = MNull(TblCons("Modelo"))
           TxtSerie = MNull(TblCons("Serie"))
           TxtSubserie = MNull(TblCons("Subserie"))
           TxtDocumentoFiscal = MNull(TblCons("Documento"))
           TxtChaveDoc = MNull(TblCons("ChaveDoc"))
           TxtData = MNull(TblCons("Data"))
           TxtItem = MNull(TblCons("Item"))
           TxtValor = PFormat(TblCons("Valor"), "999999999#,##")
        End If
        Set TblCons = Nothing
        SQL = " DELETE LivCodApuracaoVrE112" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        SQL = SQL + " AND   Codigo = " + MSqlStr(Codigo)
        AbreTabela.SqlSELECT (SQL)
        SQL = " DELETE LivCodApuracaoVrE113" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        SQL = SQL + " AND   Codigo = " + MSqlStr(Codigo)
        AbreTabela.SqlSELECT (SQL)
        FraE112.Visible = True
        DoEvents
        DescricaoParticipante
        DescricaoItem
        For A = 0 To 5
            TxtGridItem(A) = ""
        Next A
        TxtDocumento.SetFocus
        Exit Sub
    End If
    For A = 0 To 5
        TxtGridItem(A) = ""
    Next A
    TxtGridItem(0).SetFocus
End Sub
Private Sub Carrega_Gnre_GO()
    '****************************************************************************************************************************
    SQL = " DELETE LivCodApuracaoVrTmp " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr("GO050006")
    SQL = SQL + " AND   Tipo = " + MSqlStr("4")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT Max(Sequencia)FROM LivCodApuracaoVrTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblCons(0)) Then
        Sequencia = 1
    Else
        Sequencia = TblCons(0) + 1
    End If
    Set TblCons = Nothing
    Sequencia = MFormat(Sequencia, "####")
    '****************************************************************************************************************************
    SQL = "SELECT Max(Sequencia)FROM LivCodApuracaoVrTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCons(0))) Then
        If Sequencia < TblCons(0) + 1 Then
            Sequencia = TblCons(0) + 1
            Sequencia = MFormat(Sequencial, "####")
        End If
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(TO_NUMBER(REPLACE(GareValor,',','.'))) AS GareValor" + Chr(13)
    SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_Entradas" + Link + Chr(13)
    SQL = SQL + " WHERE Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlNum(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND TO_NUMBER(REPLACE(GareValor,',','.'))<> 0" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Obs = "RECOLHIMENTO PAGAMENTO ANTECIPADO"
            SQL = "INSERT INTO LivCodApuracaoVrTmp(" + Chr(13)
            SQL = SQL + "Empresa" + "," + Chr(13)
            SQL = SQL + "MesAno" + "," + Chr(13)
            SQL = SQL + "Sequencia" + "," + Chr(13)
            SQL = SQL + "Codigo" + "," + Chr(13)
            SQL = SQL + "Tipo" + "," + Chr(13)
            SQL = SQL + "Valor" + "," + Chr(13)
            SQL = SQL + "Observacao" + ")" + Chr(13)
            SQL = SQL + "VALUES(" + Chr(13)
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
            SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + "," + Chr(13)
            SQL = SQL + MSqlStr(Sequencia) + "," + Chr(13)
            SQL = SQL + MSqlStr("GO050006") + "," + Chr(13)
            SQL = SQL + MSqlStr("4") + "," + Chr(13)
            SQL = SQL + MSqlNum(TblCons("GareValor")) + "," + Chr(13)
            SQL = SQL + MSqlStr(Obs) + ")" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            Sequencia = MFormat(Sequencia + 1, "####")
            TblCons.MoveNext
        Wend
    End If
    '****************************************************************************************************************************
    DisplayItem
    '****************************************************************************************************************************
    For A = 0 To 5
        TxtGridItem(A) = ""
    Next A
    TxtGridItem(0).SetFocus
End Sub
'*********************************************************************************************************************************
Private Sub Carrega_FecoEp_RO()
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    SQL = " DELETE LivCodApuracaoVrTmp " + Chr(13)
    If EmpresaUF = "RO" Then
        SQL = SQL + " WHERE Codigo = " + MSqlStr("RO050010")
    End If
    SQL = SQL + " AND   Tipo = " + MSqlStr("5")
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "SELECT Max(Sequencia)FROM LivCodApuracaoVrTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblCons(0)) Then
        Sequencia = 1
    Else
        Sequencia = TblCons(0) + 1
    End If
    Set TblCons = Nothing
    Sequencia = MFormat(Sequencia, "####")
    '*****************************************************************************************************************************
    SQL = "SELECT Max(Sequencia)FROM LivCodApuracaoVrTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCons(0))) Then
        If Sequencia < TblCons(0) + 1 Then
            Sequencia = TblCons(0) + 1
            Sequencia = MFormat(Sequencial, "####")
        End If
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = " SELECT SUM(Fcp) AS Fcp" + Chr(13)
    SQL = SQL + " FROM  (" + Chr(13)
    SQL = SQL + "        SELECT" + Chr(13)
    SQL = SQL + "        SUM(-NVL(I.Fecp,0)) AS Fcp" + Chr(13)
    SQL = SQL + "        FROM  EstGems G,EstGemsItem I" + Chr(13)
    SQL = SQL + "        WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + "        AND G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "        AND G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "        AND NVL(I.Fecp,0) > 0" + Chr(13)
    SQL = SQL + "        AND G.Tipomovimento in (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + "        UNION ALL" + Chr(13)
    SQL = SQL + "        SELECT" + Chr(13)
    SQL = SQL + "        SUM(NVL(I.Fecp,0)) AS Fcp" + Chr(13)
    SQL = SQL + "        FROM   VendaPedido V,VendaPedidoItem I" + Chr(13)
    SQL = SQL + "        WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + "        AND V.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "        AND V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "        AND NVL(I.Fecp,0) > 0" + Chr(13)
    SQL = SQL + "        AND V.SituacaoDocFiscal NOT IN ('02', '04', '05')" + Chr(13)
    SQL = SQL + "        AND V.Tipomovimento in (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + "        UNION ALL" + Chr(13)
    SQL = SQL + "        SELECT" + Chr(13)
    SQL = SQL + "        SUM(NVL (I.Valor_Fcp,0)) AS Fcp" + Chr(13)
    SQL = SQL + "        FROM  VendaEcf V,VendaEcfCupomItem I, VendaEcfCupom C" + Chr(13)
    SQL = SQL + "        WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + "        AND I.Registro = C.Registro" + Chr(13)
    SQL = SQL + "        AND I.Cupom = C.Cupom" + Chr(13)
    SQL = SQL + "        AND V.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "        AND V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "        AND NVL(I.Valor_Fcp,0) > 0" + Chr(13)
    SQL = SQL + "        AND C.Situacao = '00'" + Chr(13)
    If EmpresaUF = "RO" Then
        SQL = SQL + "        UNION ALL" + Chr(13)
        SQL = SQL + " SELECT SUM(Fcp) AS Fcp" + Chr(13)
        SQL = SQL + " FROM  (" + Chr(13)
        SQL = SQL + "        SELECT" + Chr(13)
        SQL = SQL + "        SUM(ROUND(I.Total * .02,2)) AS Fcp" + Chr(13)
        SQL = SQL + "        FROM  EstGems G,EstGemsItem I" + Chr(13)
        SQL = SQL + "        WHERE G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "        AND G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + "        AND G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "        AND G.Tipomovimento in (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
        SQL = SQL + "        AND SUBSTR(G.Cfop,1,1) = '2'" + Chr(13)
        SQL = SQL + "        AND I.Produto IN (SELECT Codigo FROM CadProduto WHERE IncideFcp = '1')" + Chr(13)
        SQL = SQL + "       )" + Chr(13)
     End If
    SQL = SQL + "       )" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons("Fcp") > 0 Then
        Obs = "FECOEP"
        SQL = "INSERT INTO LivCodApuracaoVrTmp(" + Chr(13)
        SQL = SQL + "Empresa" + "," + Chr(13)
        SQL = SQL + "MesAno" + "," + Chr(13)
        SQL = SQL + "Sequencia" + "," + Chr(13)
        SQL = SQL + "Codigo" + "," + Chr(13)
        SQL = SQL + "Tipo" + "," + Chr(13)
        SQL = SQL + "Valor" + "," + Chr(13)
        SQL = SQL + "Observacao" + ")" + Chr(13)
        SQL = SQL + "VALUES(" + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + "," + Chr(13)
        SQL = SQL + MSqlStr(Sequencia) + "," + Chr(13)
        If EmpresaUF = "RO" Then
            SQL = SQL + MSqlStr("RO050010") + "," + Chr(13)
        End If
        SQL = SQL + MSqlStr("5") + "," + Chr(13)
        SQL = SQL + MSqlNum(TblCons("Fcp")) + "," + Chr(13)
        SQL = SQL + MSqlStr(Obs) + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    Else
        MsgBox "     VALOR DE FCP POSSUI MAIS" + Chr(13) + "     CRÉDITOS DO QUE DÉBITOS" + Chr(13) + Chr(13) + "(LANÇAMENTO NÃO SERÁ REALIZADO)", vbInformation, "ATENÇÃO !!!"
    End If
    '*****************************************************************************************************************************
    DisplayItem
    '*****************************************************************************************************************************
    For A = 0 To 5
        TxtGridItem(A) = ""
    Next A
    '*****************************************************************************************************************************
    If EmpresaUF = "RO" Then
        '*************************************************************************************************************************
        SQL = " SELECT SUM(Fcp) AS Fcp" + Chr(13)
        SQL = SQL + " FROM  (" + Chr(13)
        SQL = SQL + "        SELECT" + Chr(13)
        SQL = SQL + "        SUM(NVL(I.Fecp,0)) AS Fcp" + Chr(13)
        SQL = SQL + "        FROM   VendaPedido V,VendaPedidoItem I" + Chr(13)
        SQL = SQL + "        WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + "        AND V.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + "        AND V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "        AND NVL(I.Fecp,0) > 0" + Chr(13)
        SQL = SQL + "        AND V.SituacaoDocFiscal NOT IN ('02', '04', '05')" + Chr(13)
        SQL = SQL + "        AND V.Tipomovimento in (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
        SQL = SQL + "        UNION ALL" + Chr(13)
        SQL = SQL + "        SELECT" + Chr(13)
        SQL = SQL + "        SUM(NVL (I.Valor_Fcp,0)) AS Fcp" + Chr(13)
        SQL = SQL + "        FROM  VendaEcf V,VendaEcfCupomItem I, VendaEcfCupom C" + Chr(13)
        SQL = SQL + "        WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + "        AND I.Registro = C.Registro" + Chr(13)
        SQL = SQL + "        AND I.Cupom = C.Cupom" + Chr(13)
        SQL = SQL + "        AND V.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + "        AND V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "        AND NVL(I.Valor_Fcp,0) > 0" + Chr(13)
        SQL = SQL + "        AND C.Situacao = '00'" + Chr(13)
        SQL = SQL + "       )" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        FcpSaida = MVal(TblCons("Fcp"))
        Set TblCons = Nothing
        '*************************************************************************************************************************
        SQL = " SELECT SUM(Fcp) AS Fcp" + Chr(13)
        SQL = SQL + " FROM  (" + Chr(13)
        SQL = SQL + "        SELECT" + Chr(13)
        SQL = SQL + "        SUM(-NVL(I.Fecp,0)) AS Fcp" + Chr(13)
        SQL = SQL + "        FROM  EstGems G,EstGemsItem I" + Chr(13)
        SQL = SQL + "        WHERE G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "        AND G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + "        AND G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "        AND NVL(I.Fecp,0) > 0" + Chr(13)
        SQL = SQL + "        AND G.Tipomovimento in (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
        SQL = SQL + "       )" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        FcpEntrada = -MVal(TblCons("Fcp"))
        Set TblCons = Nothing
        '*************************************************************************************************************************
        TxtFcpSaida = MFormat(FcpSaida, "999999999999#,##")
        TxtFcpEntrada = MFormat(FcpEntrada, "999999999999#,##")
        '*************************************************************************************************************************
        Calcular
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    TxtGridItem(0).SetFocus
    '*****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub Carrega_EstornoDebito_RO()
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    SQL = " DELETE LivCodApuracaoVrTmp " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr("RO20000004")
    SQL = SQL + " AND   Tipo = " + MSqlStr("3")
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "SELECT Max(Sequencia)FROM LivCodApuracaoVrTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblCons(0)) Then
        Sequencia = 1
    Else
        Sequencia = TblCons(0) + 1
    End If
    Set TblCons = Nothing
    Sequencia = MFormat(Sequencia, "####")
    '*****************************************************************************************************************************
    SQL = "SELECT Max(Sequencia)FROM LivCodApuracaoVrTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCons(0))) Then
        If Sequencia < TblCons(0) + 1 Then
            Sequencia = TblCons(0) + 1
            Sequencia = MFormat(Sequencial, "####")
        End If
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = " SELECT V.Nota,V.DataPedido,SUM(I.ValorIcms) AS Icms " + Chr(13)
    SQL = SQL + " FROM   VendaPedido V," + Chr(13)
    SQL = SQL + "        VendaPedidoItem I" + Chr(13)
    SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   V.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   V.EntSai = 'S'" + Chr(13)
    SQL = SQL + " AND   V.SituacaoDocFiscal NOT IN ('02', '04', '05')" + Chr(13)
    SQL = SQL + " AND   SUBSTR (V.Cfop,2,3) IN ('553','413','556')" + Chr(13)
    SQL = SQL + " GROUP BY V.Nota,V.DataPedido" + Chr(13)
    SQL = SQL + " ORDER BY V.Nota,V.DataPedido" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Obs = "NFE:" + TblCons("Nota")
            SQL = "INSERT INTO LivCodApuracaoVrTmp(" + Chr(13)
            SQL = SQL + "Empresa" + "," + Chr(13)
            SQL = SQL + "MesAno" + "," + Chr(13)
            SQL = SQL + "Sequencia" + "," + Chr(13)
            SQL = SQL + "Codigo" + "," + Chr(13)
            SQL = SQL + "Tipo" + "," + Chr(13)
            SQL = SQL + "Valor" + "," + Chr(13)
            SQL = SQL + "Observacao" + ")" + Chr(13)
            SQL = SQL + "VALUES(" + Chr(13)
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
            SQL = SQL + MSqlStr(Format(TblCons("DataPedido"), "MMYY")) + "," + Chr(13)
            SQL = SQL + MSqlStr(Sequencia) + "," + Chr(13)
            SQL = SQL + MSqlStr("RO20000004") + "," + Chr(13)
            SQL = SQL + MSqlStr("3") + "," + Chr(13)
            SQL = SQL + MSqlNum(TblCons("Icms")) + "," + Chr(13)
            SQL = SQL + MSqlStr(Obs) + ")" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            TblCons.MoveNext
            '*********************************************************************************************************************
        Wend
        Set TblCons = Nothing
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    DisplayItem
    '*****************************************************************************************************************************
    For A = 0 To 5
        TxtGridItem(A) = ""
    Next A
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    TxtGridItem(0).SetFocus
    '*****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub Carrega_EstornoDebito_RS()
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    SQL = " DELETE LivCodApuracaoVrTmp " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr("RS001503")
    SQL = SQL + " AND   Tipo = " + MSqlStr("1")
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " DELETE LivCodApuracaoVrTmp " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr("RS031407")
    SQL = SQL + " AND   Tipo = " + MSqlStr("4")
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " DELETE LivCodApuracaoVrTmp " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr("RS051507")
    SQL = SQL + " AND   Tipo = " + MSqlStr("1")
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "SELECT Max(Sequencia)FROM LivCodApuracaoVrTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblCons(0)) Then
        Sequencia = 1
    Else
        Sequencia = TblCons(0) + 1
    End If
    Set TblCons = Nothing
    Sequencia = MFormat(Sequencia, "####")
    '*****************************************************************************************************************************
    SQL = "SELECT Max(Sequencia)FROM LivCodApuracaoVrTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCons(0))) Then
        If Sequencia < TblCons(0) + 1 Then
            Sequencia = TblCons(0) + 1
            Sequencia = MFormat(Sequencial, "####")
        End If
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = "  SELECT G.Documento AS Nota,G.Data,SUM(I.ValorIcmsDifal) AS Icms" + Chr(13)
    SQL = SQL + "  FROM   EstGems G," + Chr(13)
    SQL = SQL + "         EstGemsItem I" + Chr(13)
    SQL = SQL + "  WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + "  AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "  AND   G.Data  " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "  AND   G.TipoGems = '1'" + Chr(13)
    SQL = SQL + "  AND   G.SituacaoDocFiscal NOT IN ('02', '04', '05')" + Chr(13)
    SQL = SQL + "  AND   SUBSTR (G.Cfop,2,3) IN ('551','102','556','353','551','949')" + Chr(13)
    SQL = SQL + "  AND   I.Icms < 6" + Chr(13)
    SQL = SQL + "  AND   I.ValorIcms <> 0" + Chr(13)
    SQL = SQL + "  AND   I.ValorIcmsDifal <> 0" + Chr(13)
    SQL = SQL + "  GROUP BY  G.Documento,G.Data" + Chr(13)
    SQL = SQL + "  ORDER BY  G.Documento,G.Data" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            If TblCons("Icms") <> 0 Then
                '*****************************************************************************************************************
                Obs = "NFE:" + TblCons("Nota")
                '*****************************************************************************************************************
                SQL = "INSERT INTO LivCodApuracaoVrTmp(" + Chr(13)
                SQL = SQL + "Empresa" + "," + Chr(13)
                SQL = SQL + "MesAno" + "," + Chr(13)
                SQL = SQL + "Sequencia" + "," + Chr(13)
                SQL = SQL + "Codigo" + "," + Chr(13)
                SQL = SQL + "Tipo" + "," + Chr(13)
                SQL = SQL + "Valor" + "," + Chr(13)
                SQL = SQL + "Observacao" + ")" + Chr(13)
                SQL = SQL + "VALUES(" + Chr(13)
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
                SQL = SQL + MSqlStr(Format(TblCons("Data"), "MMYY")) + "," + Chr(13)
                SQL = SQL + MSqlStr(Sequencia) + "," + Chr(13)
                SQL = SQL + MSqlStr("RS001503") + "," + Chr(13)
                SQL = SQL + MSqlStr("1") + "," + Chr(13)
                SQL = SQL + MSqlNum(TblCons("Icms")) + "," + Chr(13)
                SQL = SQL + MSqlStr(Obs) + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                Sequencia = Sequencia + 1
                Sequencia = MFormat(Sequencia, "####")
                '*****************************************************************************************************************
            End If
            TblCons.MoveNext
            '*********************************************************************************************************************
        Wend
        Set TblCons = Nothing
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    '********************************************* FECP **************************************************************************
    '*****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " NVL (SUM (NVL (I.Fecp,0)) ,0) AS Fcp" + Chr(13)
    SQL = SQL + " FROM  VendaPedido V,VendaPedidoItem I" + Chr(13)
    SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   V.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   SUBSTR (I.Cfop,2,3) <> '929'" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    FcpPedido = MVal(TblCons("Fcp"))
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = "  SELECT" + Chr(13)
    SQL = SQL + " SUM(I.Valor_Fcp) AS Fcp" + Chr(13)
    SQL = SQL + " FROM  VendaEcf V,VendaEcfCupomItem I" + Chr(13)
    SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   V.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    FcpEcf = MVal(TblCons("Fcp"))
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    If FcpPedido + FcpEcf > 0 Then
        '*************************************************************************************************************************
        Obs = "DÉBITO FECP"
        SQL = "INSERT INTO LivCodApuracaoVrTmp(" + Chr(13)
        SQL = SQL + "Empresa" + "," + Chr(13)
        SQL = SQL + "MesAno" + "," + Chr(13)
        SQL = SQL + "Sequencia" + "," + Chr(13)
        SQL = SQL + "Codigo" + "," + Chr(13)
        SQL = SQL + "Tipo" + "," + Chr(13)
        SQL = SQL + "Valor" + "," + Chr(13)
        SQL = SQL + "Observacao" + ")" + Chr(13)
        SQL = SQL + "VALUES(" + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + "," + Chr(13)
        SQL = SQL + MSqlStr(Sequencia) + "," + Chr(13)
        SQL = SQL + MSqlStr(" RS051507") + "," + Chr(13)
        SQL = SQL + MSqlStr("1") + "," + Chr(13)
        SQL = SQL + MSqlNum(FcpPedido + FcpEcf) + "," + Chr(13)
        SQL = SQL + MSqlStr(Obs) + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        Sequencia = Sequencia + 1
        '*************************************************************************************************************************
        Sequencia = MFormat(Sequencia, "####")
        '*************************************************************************************************************************
        Obs = "ESTONO DÉBITO FECP"
        SQL = "INSERT INTO LivCodApuracaoVrTmp(" + Chr(13)
        SQL = SQL + "Empresa" + "," + Chr(13)
        SQL = SQL + "MesAno" + "," + Chr(13)
        SQL = SQL + "Sequencia" + "," + Chr(13)
        SQL = SQL + "Codigo" + "," + Chr(13)
        SQL = SQL + "Tipo" + "," + Chr(13)
        SQL = SQL + "Valor" + "," + Chr(13)
        SQL = SQL + "Observacao" + ")" + Chr(13)
        SQL = SQL + "VALUES(" + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + "," + Chr(13)
        SQL = SQL + MSqlStr(Sequencia) + "," + Chr(13)
        SQL = SQL + MSqlStr("RS031407") + "," + Chr(13)
        SQL = SQL + MSqlStr("4") + "," + Chr(13)
        SQL = SQL + MSqlNum(FcpPedido + FcpEcf) + "," + Chr(13)
        SQL = SQL + MSqlStr(Obs) + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        Sequencia = Sequencia + 1
        '*************************************************************************************************************************
        Sequencia = MFormat(Sequencia, "####")
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    DisplayItem
    '*****************************************************************************************************************************
    For A = 0 To 5
        TxtGridItem(A) = ""
    Next A
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    TxtGridItem(0).SetFocus
    '*****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub Carrega_EnergiaEletrica_RO()
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    SQL = " DELETE LivCodApuracaoVrTmp " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(" RO020036")
    SQL = SQL + " AND   Tipo = " + MSqlStr("3")
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "SELECT Max(Sequencia)FROM LivCodApuracaoVrTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblCons(0)) Then
        Sequencia = 1
    Else
        Sequencia = TblCons(0) + 1
    End If
    Set TblCons = Nothing
    Sequencia = MFormat(Sequencia, "####")
    '*****************************************************************************************************************************
    SQL = "SELECT Max(Sequencia)FROM LivCodApuracaoVrTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCons(0))) Then
        If Sequencia < TblCons(0) + 1 Then
            Sequencia = TblCons(0) + 1
            Sequencia = MFormat(Sequencial, "####")
        End If
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = " SELECT Documento AS Nota,Data,Icms " + Chr(13)
    SQL = SQL + " FROM   EstGems E, CobDocTipo C" + Chr(13)
    SQL = SQL + " WHERE E.DocumentoEspecie = C.Codigo" + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   TipoGems = '1'" + Chr(13)
    SQL = SQL + " AND   ModeloFiscal IN ('06', '66')" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '*********************************************************************************************************************
            If TblCons("Icms") > 0 Then
                '*****************************************************************************************************************
                Obs = "ENERGIA ELETRICA CONFORME DOCUMENTO : " + TblCons("Nota")
                SQL = "INSERT INTO LivCodApuracaoVrTmp(" + Chr(13)
                SQL = SQL + "Empresa" + "," + Chr(13)
                SQL = SQL + "MesAno" + "," + Chr(13)
                SQL = SQL + "Sequencia" + "," + Chr(13)
                SQL = SQL + "Codigo" + "," + Chr(13)
                SQL = SQL + "Tipo" + "," + Chr(13)
                SQL = SQL + "Valor" + "," + Chr(13)
                SQL = SQL + "Observacao" + ")" + Chr(13)
                SQL = SQL + "VALUES(" + Chr(13)
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
                SQL = SQL + MSqlStr(Format(TblCons("Data"), "MMYY")) + "," + Chr(13)
                SQL = SQL + MSqlStr(Sequencia) + "," + Chr(13)
                SQL = SQL + MSqlStr(" RO020036") + "," + Chr(13)
                SQL = SQL + MSqlStr("3") + "," + Chr(13)
                SQL = SQL + MSqlNum(TblCons("Icms")) + "," + Chr(13)
                SQL = SQL + MSqlStr(Obs) + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                Sequencia = Sequencia + 1
                '*****************************************************************************************************************
            End If
            '*********************************************************************************************************************
            TblCons.MoveNext
            '*********************************************************************************************************************
        Wend
        Set TblCons = Nothing
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    DisplayItem
    '*****************************************************************************************************************************
    For A = 0 To 5
        TxtGridItem(A) = ""
    Next A
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    TxtGridItem(0).SetFocus
    '*****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub Carrega_CreditoCiap_RO()
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    SQL = " DELETE LivCodApuracaoVrTmp " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(" RO020021")
    SQL = SQL + " AND   Tipo = " + MSqlStr("3")
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "SELECT Max(Sequencia)FROM LivCodApuracaoVrTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblCons(0)) Then
        Sequencia = 1
    Else
        Sequencia = TblCons(0) + 1
    End If
    Set TblCons = Nothing
    Sequencia = MFormat(Sequencia, "####")
    '*****************************************************************************************************************************
    SQL = "SELECT Max(Sequencia)FROM LivCodApuracaoVrTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCons(0))) Then
        If Sequencia < TblCons(0) + 1 Then
            Sequencia = TblCons(0) + 1
            Sequencia = MFormat(Sequencial, "####")
        End If
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = " SELECT ROUND(SUM(M.Debito*I.Fator),2) AS VrCiap" + Chr(13)
    SQL = SQL + " FROM LivCiapMov M," + Chr(13)
    SQL = SQL + "      LivCiapFatOrItem I" + Chr(13)
    SQL = SQL + " WHERE M.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   M.Empresa = I.Empresa" + Chr(13)
    SQL = SQL + " AND   M.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   TO_CHAR(M.Data,'MMRR') = I.Mesano" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '*********************************************************************************************************************
            If TblCons("VrCiap") > 0 Then
                '*****************************************************************************************************************
                Obs = "CRÉDITO CIAP"
                SQL = "INSERT INTO LivCodApuracaoVrTmp(" + Chr(13)
                SQL = SQL + "Empresa" + "," + Chr(13)
                SQL = SQL + "MesAno" + "," + Chr(13)
                SQL = SQL + "Sequencia" + "," + Chr(13)
                SQL = SQL + "Codigo" + "," + Chr(13)
                SQL = SQL + "Tipo" + "," + Chr(13)
                SQL = SQL + "Valor" + "," + Chr(13)
                SQL = SQL + "Observacao" + ")" + Chr(13)
                SQL = SQL + "VALUES(" + Chr(13)
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
                SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + "," + Chr(13)
                SQL = SQL + MSqlStr(Sequencia) + "," + Chr(13)
                SQL = SQL + MSqlStr(" RO020021") + "," + Chr(13)
                SQL = SQL + MSqlStr("3") + "," + Chr(13)
                SQL = SQL + MSqlNum(TblCons("VrCiap")) + "," + Chr(13)
                SQL = SQL + MSqlStr(Obs) + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                Sequencia = Sequencia + 1
                '*****************************************************************************************************************
                Sequencia = MFormat(Sequencia, "####")
                '*****************************************************************************************************************
            End If
            '*********************************************************************************************************************
            TblCons.MoveNext
            '*********************************************************************************************************************
        Wend
        Set TblCons = Nothing
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    DisplayItem
    '*****************************************************************************************************************************
    For A = 0 To 5
        TxtGridItem(A) = ""
    Next A
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    TxtGridItem(0).SetFocus
    '*****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
'************************************************* E115 *************************************************************************
'********************************************************************************************************************************
Private Sub CmdE115_GotFocus(Index As Integer)
    ScrollE115.Value = 0
    FraE115Navega.Left = 0
End Sub
Private Sub CmdE115_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdE115_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then CmdE115(Index).SetFocus
End Sub
Private Sub CmdE115_Click(Index As Integer)
    If ColunaE115Sel = "" Then ColunaE115Sel = "Codigo"
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " LivCodApuracaoE115Tmp.Codigo As " + DBGridE115.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " LivE115.Descricao As " + DBGridE115.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " LivCodApuracaoE115Tmp.Valor As " + DBGridE115.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " LivCodApuracaoE115Tmp.Observacao As " + DBGridE115.Columns(3).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  LivCodApuracaoE115Tmp," + Chr(13)
        SQL = SQL + "       LivE115," + Chr(13)
        SQL = SQL + " WHERE LivCodApuracaoE115Tmp.Codigo = LivE115.Codigo "
        '************************************************************************************************************************
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaE115Sel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaE115Sel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",LivCodApuracaoE115Tmp.Codigo"
        Else
            SQL = SQL + " ORDER BY LivCodApuracaoE115Tmp.Codigo"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridLivCodApuracaoE115.Close
        On Error GoTo 0
        TblGridLivCodApuracaoE115.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridE115.DataSource = TblGridLivCodApuracaoE115
        If Not (TblGridLivCodApuracaoE115.EOF) Then TblGridLivCodApuracaoE115.MoveFirst
        '************************************************************************************************************************
        CmdE115Disp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridE115(0) = "" Then
        TxtGridE115(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtGridE115(0) = "" Then TxtGridE115(0).SetFocus: Exit Sub
    If TxtGridE115(1) = "" Then TxtGridE115(1).SetFocus: Exit Sub
    If TxtGridE115(2) = "" Then TxtGridE115(2).SetFocus: Exit Sub
   'If TxtGridE115(3) = "" Then TxtGridE115(3).SetFocus: Exit Sub
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivCodApuracaoE115Tmp " + Chr(13)
    SQL = SQL + " WHERE  Codigo = " + MSqlStr(TxtGridE115(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO LivCodApuracaoE115Tmp (" + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "Codigo" + ", " + Chr(13)
        SQL = SQL + "MesAno" + ", " + Chr(13)
        SQL = SQL + "Valor" + ", " + Chr(13)
        SQL = SQL + "Observacao" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridE115(0)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridE115(2)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridE115(3)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayE115
    '****************************************************************************************************************************
    For A = 0 To 3
        TxtGridE115(A) = ""
    Next A
    TxtGridE115(0).SetFocus
End Sub
Private Sub DisplayE115()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " LivCodApuracaoE115Tmp.Codigo As " + DBGridE115.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " LivE115.Descricao As " + DBGridE115.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " LivCodApuracaoE115Tmp.Valor As " + DBGridE115.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " LivCodApuracaoE115Tmp.Observacao As " + DBGridE115.Columns(3).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  LivCodApuracaoE115Tmp," + Chr(13)
    SQL = SQL + "       LivE115" + Chr(13)
    SQL = SQL + " WHERE LivCodApuracaoE115Tmp.Codigo = LivE115.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY LivCodApuracaoE115Tmp.Codigo"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivCodApuracaoE115.Close
    On Error GoTo 0
    TblGridLivCodApuracaoE115.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridE115.DataSource = TblGridLivCodApuracaoE115
    If Not (TblGridLivCodApuracaoE115.EOF) Then TblGridLivCodApuracaoE115.MoveLast
    '****************************************************************************************************************************
    CmdE115Scroll.Min = 1
    If TblGridLivCodApuracaoE115.RecordCount > 2 Then
        CmdE115Scroll.Max = TblGridLivCodApuracaoE115.RecordCount
    Else
        CmdE115Scroll.Max = 2
    End If
    CmdE115Scroll.Value = CmdE115Scroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdE115First_Click()
    On Error Resume Next
    If Not (TblGridLivCodApuracaoE115.EOF) Then TblGridLivCodApuracaoE115.MoveFirst
    CmdE115First.SetFocus
    '****************************************************************************************************************************
    CmdE115Scroll.Min = 1
    CmdE115Scroll.Value = 1
    CmdE115Disp
    '****************************************************************************************************************************
End Sub
Private Sub CmdE115Previous_Click()
    On Error Resume Next
    If Not TblGridLivCodApuracaoE115.BOF Then TblGridLivCodApuracaoE115.MovePrevious
    If DBGridE115.Row < 0 Then TblGridLivCodApuracaoE115.MoveFirst
    CmdE115Previous.SetFocus
    '****************************************************************************************************************************
    If CmdE115Scroll.Value > CmdE115Scroll.Min Then CmdE115Scroll.Value = CmdE115Scroll.Value - 1
    CmdE115Disp
    '****************************************************************************************************************************
End Sub
Private Sub CmdE115Next_Click()
    On Error Resume Next
    If Not TblGridLivCodApuracaoE115.EOF Then TblGridLivCodApuracaoE115.MoveNext
    If DBGridE115.Row < 0 Then TblGridLivCodApuracaoE115.MoveLast
    CmdE115Next.SetFocus
    '****************************************************************************************************************************
    If CmdE115Scroll.Value < CmdE115Scroll.Max Then CmdE115Scroll.Value = CmdE115Scroll.Value + 1
    CmdE115Disp
    '****************************************************************************************************************************
End Sub
Private Sub CmdE115Last_Click()
    On Error Resume Next
    If Not (TblGridLivCodApuracaoE115.EOF) Then TblGridLivCodApuracaoE115.MoveLast
    CmdE115Last.SetFocus
    '****************************************************************************************************************************
    CmdE115Scroll.Min = 1
    CmdE115Scroll.Value = CmdE115Scroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdE115Scroll_Scroll()
    On Error Resume Next
    If Not (TblGridLivCodApuracaoE115.EOF) Then TblGridLivCodApuracaoE115.MoveFirst
    For A = 1 To CmdE115Scroll.Value - 1
        If Not TblGridLivCodApuracaoE115.EOF Then TblGridLivCodApuracaoE115.MoveNext
    Next A
    If DBGridE115.Row < 0 Then TblGridLivCodApuracaoE115.MoveLast
    CmdE115Disp
End Sub
Private Sub CmdE115Disp()
    On Error Resume Next
    ColunaE115Sel = DBGridE115.Columns(DBGridE115.SelStartCol).DataField
    CmdE115(2).ToolTipText = "Classificar por " + ColunaE115Sel
    On Error Resume Next
    For A = 0 To 3
        TxtGridE115(A) = DBGridE115.Columns(A)
    Next A
End Sub
Private Sub DBGridE115_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaE115Sel = DBGridE115.Columns(DBGridE115.SelStartCol).DataField
    CmdE115(2).ToolTipText = "Classificar por " + ColunaE115Sel
    On Error Resume Next
    For A = 0 To 3
        TxtGridE115(A) = DBGridE115.Columns(A)
    Next A
    TxtGridE115(0).SetFocus
End Sub
Private Sub TxtGridE115_GotFocus(Index As Integer)
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    '****************************************************************************************************************************
    TxtGridE115(Index).SelStart = 0
    TxtGridE115(Index).SelLength = Len(TxtGridE115(Index))
    TxtGridE115(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridE115(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollE115.Value = ScrollPosicao
    FraE115Navega.Left = -ScrollE115.Value
End Sub
Private Sub TxtGridE115_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridE115(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridE115(Index)
            FrmGridLivE115.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridE115_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridE115(0) = "" Then CmdSpedE115_Sair.SetFocus: Exit Sub
        If Index = 0 Then Index = 2: TxtGridE115(2).SetFocus: Exit Sub
        If Index = 3 Then
            CmdE115(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridE115_LostFocus(Index As Integer)
    Dim Masc(3) As String
    Masc(0) = ""                        'Codigo
    Masc(1) = ""                        'Descricao
    Masc(2) = "99999999#,##"            'Valor
    Masc(3) = ""                        'Observacao
    TxtGridE115(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridE115(0) = "" And FocoPoint = False Then
        For A = 0 To 3
            TxtGridE115(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridE115(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridE115(Index): Mascara: TxtGridE115(Index) = MascRet
        End If
        If Index = 0 Then
            TxtGridE115(Index) = Left(TxtGridE115(Index), 8)
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " LivCodApuracaoE115Tmp.Codigo As " + DBGridE115.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " LivE115.Descricao As " + DBGridE115.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " LivCodApuracaoE115Tmp.Valor As " + DBGridE115.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " LivCodApuracaoE115Tmp.Observacao As " + DBGridE115.Columns(3).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  LivCodApuracaoE115Tmp," + Chr(13)
            SQL = SQL + "       LivE115" + Chr(13)
            SQL = SQL + " WHERE LivCodApuracaoE115Tmp.Codigo = LivE115.Codigo " + Chr(13)
            SQL = SQL + " AND   LivCodApuracaoE115Tmp.Codigo = " + MSqlStr(TxtGridE115(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 3
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridE115(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridE115(A): Mascara: TxtGridE115(A) = MascRet
                        End If
                    Else
                        TxtGridE115(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
        If Index = 0 Then
                SQL = "SELECT * FROM LivE115 " + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtGridE115(Index))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    MsgBox "Não Cadastrado", vbInformation, "Atenção"
                    TxtGridE115(Index).SetFocus
                    Set TblCons = Nothing
                    Exit Sub
                Else
                    TxtGridE115(Index + 1) = TblCons("Descricao")
                    If CDate(MDataPri(TblWorkEmp("Data"))) < CDate(TblCons("Inicio")) Or CDate(MDataUlt(TblWorkEmp("Data"))) > CDate(TblCons("Termino")) Then
                        MsgBox "Codigo Fora da Validade", vbInformation, "Atenção"
                        TxtGridE115(Index).SetFocus
                        Set TblCons = Nothing
                        Exit Sub
                    End If
                End If
        End If
        Set TblCons = Nothing
    End If
End Sub
Private Sub BuscarObsFiscais()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    For A = 0 To 5
        TxtGridItem(A) = ""
    Next A
    '****************************************************************************************************************************
    SQL = " DELETE LivCodApuracaoVr" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND Mesano = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND SUBSTR(Observacao,1,5) = 'C197-'" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE LivCodApuracaoVrTmp" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND Mesano = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND SUBSTR(Observacao,1,5) = 'C197-'" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE LivCodApuracaoVrTmp" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Codigo IN (SELECT CodAjusteApur FROM EstGemsSpedObs" + Chr(13)
    SQL = SQL + "                  WHERE Registro IN(SELECT Registro FROM EstGems" + Chr(13)
    SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                                    AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "                                   )" + Chr(13)
    SQL = SQL + "                  UNION" + Chr(13)
    SQL = SQL + "                  SELECT CodAjusteApur FROM VendaPedidoSpedObs" + Chr(13)
    SQL = SQL + "                  WHERE Registro IN(SELECT Registro FROM VendaPedido" + Chr(13)
    SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                                    AND   DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "                                   )" + Chr(13)
    SQL = SQL + "                  )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT Registro,CodAjuste,CodAjusteApur,DescrComplementar,SUM(Icms) AS Icms FROM EstGemsSpedObs" + Chr(13)
    SQL = SQL + " WHERE Registro IN(SELECT Registro FROM EstGems" + Chr(13)
    SQL = SQL + "                   WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                   AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "                   )" + Chr(13)
    SQL = SQL + " AND Icms > 0" + Chr(13)
    SQL = SQL + " AND CodAjusteApur IN (SELECT Codigo FROM LivCodApuracao WHERE FemFcp IS NULL)" + Chr(13)
    SQL = SQL + " GROUP BY Registro,CodAjuste,CodAjusteApur,DescrComplementar"
    Set TblConsObs = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsObs.EOF) Then
        SQL = " SELECT Sequencia,Codigo FROM LivCodApuracaoVrTmp" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        SQL = SQL + " AND   Codigo = " + MSqlStr(MNull(TblConsObs("CodAjusteApur")))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            TblConsObs.MoveFirst
            While Not (TblConsObs.EOF)
                '****************************************************************************************************************
                SQL = "SELECT Max(Sequencia) FROM LivCodApuracaoVrTmp"
                Set TblConsSeq = AbreTabela.SqlSELECT(SQL)
                If IsNull(TblConsSeq(0)) Then
                    Sequencial = 1
                Else
                    Sequencial = TblConsSeq(0) + 1
                End If
                Set TblConsSeq = Nothing
                Sequencial = MFormat(Sequencial, "####")
                '****************************************************************************************************************
                SQL = " SELECT Documento,DocumentoEspecie,DocumentoData FROM EstGems" + Chr(13)
                SQL = SQL + " WHERE Registro  = " + MSqlStr(TblConsObs("Registro")) + Chr(13)
                Set TblConsObsDoc = AbreTabela.SqlSELECT(SQL)
                Docs = " REF:" + TblConsObsDoc("DocumentoEspecie") + "-" + TblConsObsDoc("Documento") + " " + Format(TblConsObsDoc("DocumentoData"), "dd/mm/yyyy")
                Set TblConsObsDoc = Nothing
                '****************************************************************************************************************
                SQL = "INSERT INTO LivCodApuracaoVrTmp (" + Chr(13)
                SQL = SQL + "Empresa" + ", " + Chr(13)
                SQL = SQL + "MesAno" + ", " + Chr(13)
                SQL = SQL + "Sequencia" + ", " + Chr(13)
                SQL = SQL + "Codigo" + ", " + Chr(13)
                SQL = SQL + "Tipo" + ", " + Chr(13)
                SQL = SQL + "Valor" + ", " + Chr(13)
                SQL = SQL + "Observacao" + ", " + Chr(13)
                SQL = SQL + "Transferencia" + ") " + Chr(13)
                SQL = SQL + "VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(Sequencial) + ", " + Chr(13)
                SQL = SQL + MSqlStr(MNull(TblConsObs("CodAjuste"))) + ", " + Chr(13)
                If (EmpresaUF = "RS") Then
                   If Mid(TblConsObs("CodAjuste"), 3, 1) = "1" Then
                        SQL = SQL + MSqlStr("3") + ", " + Chr(13)
                   ElseIf Mid(TblConsObs("CodAjuste"), 3, 1) = "2" Then
                        SQL = SQL + MSqlStr("4") + ", " + Chr(13)
                   ElseIf Mid(TblConsObs("CodAjuste"), 3, 1) = "4" Then
                        SQL = SQL + MSqlStr("1") + ", " + Chr(13)
                   Else
                        SQL = SQL + MSqlStr("5") + ", " + Chr(13)
                   End If
                Else
                    If Mid(TblConsObs("CodAjuste"), 3, 1) = "7" And (Mid(TblConsObs("CodAjuste"), 4, 1) = "0" Or Mid(TblConsObs("CodAjuste"), 4, 1) = "2") Then
                        SQL = SQL + MSqlStr("5") + ", " + Chr(13)
                    Else
                        If Mid(TblConsObs("CodAjuste"), 4, 1) = "0" Then
                            SQL = SQL + MSqlStr("1") + ", " + Chr(13)
                        Else
                            If Mid(TblConsObs("CodAjuste"), 4, 1) = "1" Then
                                SQL = SQL + MSqlStr("2") + ", " + Chr(13)
                            Else
                                If Mid(TblConsObs("CodAjuste"), 4, 1) = "2" Then
                                    SQL = SQL + MSqlStr("3") + ", " + Chr(13)
                                Else
                                    If Mid(TblConsObs("CodAjuste"), 4, 1) = "3" Then
                                        SQL = SQL + MSqlStr("4") + ", " + Chr(13)
                                    Else
                                        If Mid(TblConsObs("CodAjuste"), 4, 1) = "4" Then
                                            SQL = SQL + MSqlStr("6") + ", " + Chr(13)
                                        Else
                                            SQL = SQL + MSqlStr("5") + ", " + Chr(13)
                                        End If
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
               'SQL = SQL + MSqlStr("3") + ", " + Chr(13)
                SQL = SQL + MSqlNum(TblConsObs("Icms")) + ", " + Chr(13)
                SQL = SQL + MSqlStr("C197-" + Left(TblConsObs("DescrComplementar") + Docs, 100)) + ", " + Chr(13)
                SQL = SQL + MSqlStr("") + ") " + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                TblConsObs.MoveNext
            Wend
        Else
            SQL = "UPDATE LivCodApuracaoVrTmp SET" + Chr(13)
            SQL = SQL + "Valor = Valor +" + MSqlNum(TblConsObs("Icms")) + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
            SQL = SQL + " AND   Codigo = " + MSqlStr(TblConsObs("CodAjusteApur")) + Chr(13)
            SQL = SQL + " AND   Sequencia = " + MSqlStr(TblCons("Sequencia"))
            AbreTabela.SqlSELECT (SQL)
        End If
        Set TblCons = Nothing
        'TblConsObs.MoveNext
    End If
    Set TblConsObs = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM VendaPedidoSpedObs" + Chr(13)
    SQL = SQL + " WHERE Registro IN(SELECT Registro FROM VendaPedido" + Chr(13)
    SQL = SQL + "                   WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                   AND   DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "                   )"
    Set TblConsObs = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsObs.EOF) Then
        SQL = " SELECT Sequencia,Codigo FROM LivCodApuracaoVrTmp" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        SQL = SQL + " AND   Codigo = " + MSqlStr(MNull(TblConsObs("CodAjusteApur")))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            TblConsObs.MoveFirst
            While Not (TblConsObs.EOF)
                '****************************************************************************************************************
                SQL = "SELECT Max(Sequencia) FROM LivCodApuracaoVrTmp"
                Set TblConsSeq = AbreTabela.SqlSELECT(SQL)
                If IsNull(TblConsSeq(0)) Then
                    Sequencial = 1
                Else
                    Sequencial = TblConsSeq(0) + 1
                End If
                Set TblConsSeq = Nothing
                Sequencial = MFormat(Sequencial, "####")
                '****************************************************************************************************************
                SQL = "INSERT INTO LivCodApuracaoVrTmp (" + Chr(13)
                SQL = SQL + "Empresa" + ", " + Chr(13)
                SQL = SQL + "MesAno" + ", " + Chr(13)
                SQL = SQL + "Sequencia" + ", " + Chr(13)
                SQL = SQL + "Codigo" + ", " + Chr(13)
                SQL = SQL + "Tipo" + ", " + Chr(13)
                SQL = SQL + "Valor" + ", " + Chr(13)
                SQL = SQL + "Observacao" + ", " + Chr(13)
                SQL = SQL + "Transferencia" + ") " + Chr(13)
                SQL = SQL + "VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)
                SQL = SQL + MSqlStr(MNull(TblConsObs("CodAjusteApur"))) + ", " + Chr(13)
                If (EmpresaUF = "RS") Then
                   If Mid(TblConsObs("CodAjuste"), 3, 1) = "1" Then
                        SQL = SQL + MSqlStr("3") + ", " + Chr(13)
                   ElseIf Mid(TblConsObs("CodAjuste"), 3, 1) = "2" Then
                        SQL = SQL + MSqlStr("4") + ", " + Chr(13)
                   ElseIf Mid(TblConsObs("CodAjuste"), 3, 1) = "4" Then
                        SQL = SQL + MSqlStr("1") + ", " + Chr(13)
                   Else
                        SQL = SQL + MSqlStr("5") + ", " + Chr(13)
                   End If
                Else
                    If Mid(TblConsObs("CodAjuste"), 3, 1) = "7" And (Mid(TblConsObs("CodAjuste"), 4, 1) = "0" Or Mid(TblConsObs("CodAjuste"), 4, 1) = "2") Then
                        SQL = SQL + MSqlStr("5") + ", " + Chr(13)
                    Else
                        If Mid(TblConsObs("CodAjuste"), 4, 1) = "0" Then
                            SQL = SQL + MSqlStr("1") + ", " + Chr(13)
                        Else
                            If Mid(TblConsObs("CodAjuste"), 4, 1) = "1" Then
                                SQL = SQL + MSqlStr("2") + ", " + Chr(13)
                            Else
                                If Mid(TblConsObs("CodAjuste"), 4, 1) = "2" Then
                                    SQL = SQL + MSqlStr("3") + ", " + Chr(13)
                                Else
                                    If Mid(TblConsObs("CodAjuste"), 4, 1) = "3" Then
                                        SQL = SQL + MSqlStr("4") + ", " + Chr(13)
                                    Else
                                        If Mid(TblConsObs("CodAjuste"), 4, 1) = "4" Then
                                            SQL = SQL + MSqlStr("6") + ", " + Chr(13)
                                        Else
                                            SQL = SQL + MSqlStr("5") + ", " + Chr(13)
                                        End If
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
               'SQL = SQL + MSqlStr("1") + ", " + Chr(13)
                SQL = SQL + MSqlNum(TblConsObs("Icms")) + ", " + Chr(13)
                SQL = SQL + MSqlStr("C197-" + Left(TblConsObs("DescrComplementar"), 100)) + ", " + Chr(13)
                SQL = SQL + MSqlStr("") + ") " + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                TblConsObs.MoveNext
            Wend
        Else
            SQL = "UPDATE LivCodApuracaoVrTmp SET" + Chr(13)
            SQL = SQL + "Valor = Valor + " + MSqlNum(TblConsObs("Icms")) + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
            SQL = SQL + " AND   Codigo = " + MSqlStr(TblConsObs("CodAjusteApur")) + Chr(13)
            SQL = SQL + " AND   Sequencia = " + MSqlStr(TblCons("Sequencia"))
            AbreTabela.SqlSELECT (SQL)
        End If
        Set TblCons = Nothing
        'TblConsObs.MoveNext
    End If
    Set TblConsObs = Nothing
    '****************************************************************************************************************************
    DisplayItem
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub DisplayItem()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " LivCodApuracaoVrTmp.Sequencia As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " LivCodApuracaoVrTmp.Codigo As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " LivCodApuracao.Nome As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " LivCodApuracaoVrTmp.Tipo As " + DBGridItem.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " LivCodApuracaoVrTmp.Valor As " + DBGridItem.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " LivCodApuracaoVrTmp.Observacao As " + DBGridItem.Columns(5).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  LivCodApuracaoVrTmp" + " ," + Chr(13)
    SQL = SQL + "       LivCodApuracao" + Chr(13)
    SQL = SQL + " WHERE LivCodApuracaoVrTmp.Codigo = LivCodApuracao.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY LivCodApuracaoVrTmp.Sequencia"
    '---------------------------------------------------------
    On Error Resume Next
    TblGridLivCodApuracaoVr.Close
    On Error GoTo 0
    TblGridLivCodApuracaoVr.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridLivCodApuracaoVr
    If Not (TblGridLivCodApuracaoVr.EOF) Then TblGridLivCodApuracaoVr.MoveLast
    '***********************************************************
    CmdItemScroll.Min = 1
    If TblGridLivCodApuracaoVr.RecordCount > 2 Then
       CmdItemScroll.Max = TblGridLivCodApuracaoVr.RecordCount
    Else
       CmdItemScroll.Max = 2
    End If
    CmdItemScroll.Value = CmdItemScroll.Max
    '***********************************************************
    For A = 0 To 7
        LblTot(A) = "0,00"
        If A <> 4 Then LblTot(A + 10) = "0,00": LblTot(A + 20) = "0,00"
    Next A
    '***********************************************************
    SQL = "SELECT DECODE(SUBSTR(Observacao,1,4),'C197', 'C197', '0000')AS Observacao, Tipo,SUM(Valor) As Total FROM LivCodApuracaoVrTmp GROUP BY DECODE(SUBSTR(Observacao,1,4),'C197', 'C197', '0000'), Tipo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
       
        If Left(TblCons("Observacao"), 4) <> "C197" Then
         If TblCons("Tipo") = "1" Then LblTot(0) = PFormat(MVal(LblTot(0)) + TblCons("Total"), "999.999.99#,##")
         If TblCons("Tipo") = "2" Then LblTot(1) = PFormat(MVal(LblTot(1)) + TblCons("Total"), "999.999.99#,##")
         If TblCons("Tipo") = "3" Then LblTot(2) = PFormat(MVal(LblTot(2)) + TblCons("Total"), "999.999.99#,##")
         If TblCons("Tipo") = "4" Then LblTot(3) = PFormat(MVal(LblTot(3)) + TblCons("Total"), "999.999.99#,##")
         If TblCons("Tipo") = "5" Then LblTot(7) = PFormat(MVal(LblTot(7)) + TblCons("Total"), "999.999.99#,##")
         If TblCons("Tipo") = "6" Then LblTot(6) = PFormat(MVal(LblTot(6)) + TblCons("Total"), "999.999.99#,##")
         If TblCons("Tipo") = "I" Then LblTot(5) = PFormat(MVal(LblTot(5)) + TblCons("Total"), "999.999.99#,##")
         
        End If
        
        If Left(TblCons("Observacao"), 4) = "C197" Then
         If TblCons("Tipo") = "1" Then LblTot(10) = PFormat(MVal(LblTot(10)) + TblCons("Total"), "999.999.99#,##")
         If TblCons("Tipo") = "2" Then LblTot(11) = PFormat(MVal(LblTot(11)) + TblCons("Total"), "999.999.99#,##")
         If TblCons("Tipo") = "3" Then LblTot(12) = PFormat(MVal(LblTot(12)) + TblCons("Total"), "999.999.99#,##")
         If TblCons("Tipo") = "4" Then LblTot(13) = PFormat(MVal(LblTot(13)) + TblCons("Total"), "999.999.99#,##")
         If TblCons("Tipo") = "5" Then LblTot(17) = PFormat(MVal(LblTot(17)) + TblCons("Total"), "999.999.99#,##")
         If TblCons("Tipo") = "6" Then LblTot(16) = PFormat(MVal(LblTot(16)) + TblCons("Total"), "999.999.99#,##")
         If TblCons("Tipo") = "I" Then LblTot(15) = PFormat(MVal(LblTot(15)) + TblCons("Total"), "999.999.99#,##")
        End If
        
         If TblCons("Tipo") = "1" Then LblTot(20) = PFormat(MVal(LblTot(0)) + MVal(LblTot(10)), "999.999.99#,##")
         If TblCons("Tipo") = "2" Then LblTot(21) = PFormat(MVal(LblTot(1)) + MVal(LblTot(11)), "999.999.99#,##")
         If TblCons("Tipo") = "3" Then LblTot(22) = PFormat(MVal(LblTot(2)) + MVal(LblTot(12)), "999.999.99#,##")
         If TblCons("Tipo") = "4" Then LblTot(23) = PFormat(MVal(LblTot(3)) + MVal(LblTot(13)), "999.999.99#,##")
         If TblCons("Tipo") = "5" Then LblTot(27) = PFormat(MVal(LblTot(7)) + MVal(LblTot(17)), "999.999.99#,##")
         If TblCons("Tipo") = "6" Then LblTot(26) = PFormat(MVal(LblTot(6)) + MVal(LblTot(16)), "999.999.99#,##")
         If TblCons("Tipo") = "I" Then LblTot(25) = PFormat(MVal(LblTot(5)) + MVal(LblTot(15)), "999.999.99#,##")
        
         TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    '***********************************************************
    Total = 0
    Total = Total + MVal(LblTot(0)) + MVal(LblTot(10))
    Total = Total + MVal(LblTot(1)) + MVal(LblTot(11))
    Total = Total - MVal(LblTot(2)) - MVal(LblTot(20))
    Total = Total - MVal(LblTot(3)) - MVal(LblTot(30))
    Total = Total + MVal(LblTot(7)) + MVal(LblTot(70))
    Total = Total + MVal(LblTot(6)) - MVal(LblTot(60))
    '***********************************************************
    LblTot(4) = PFormat(Total, "999.999.99#,##")
End Sub
Private Sub CmdItemFirst_Click()
    On Error Resume Next
    If Not (TblGridLivCodApuracaoVr.EOF) Then TblGridLivCodApuracaoVr.MoveFirst
    CmdItemFirst.SetFocus
'***********************************************************
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = 1
    CmdItemDisp
'***********************************************************
End Sub
Private Sub CmdItemPrevious_Click()
    On Error Resume Next
    If Not TblGridLivCodApuracaoVr.BOF Then TblGridLivCodApuracaoVr.MovePrevious
    If DBGridItem.Row < 0 Then TblGridLivCodApuracaoVr.MoveFirst
    CmdItemPrevious.SetFocus
'***********************************************************
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value - 1
    CmdItemDisp
'***********************************************************
End Sub
Private Sub CmdItemNext_Click()
    On Error Resume Next
    If Not TblGridLivCodApuracaoVr.EOF Then TblGridLivCodApuracaoVr.MoveNext
    If DBGridItem.Row < 0 Then TblGridLivCodApuracaoVr.MoveLast
    CmdItemNext.SetFocus
'***********************************************************
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value + 1
    CmdItemDisp
'***********************************************************
End Sub
Private Sub CmdItemLast_Click()
    On Error Resume Next
    If Not (TblGridLivCodApuracaoVr.EOF) Then TblGridLivCodApuracaoVr.MoveLast
    CmdItemLast.SetFocus
'***********************************************************
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = CmdItemScroll.Max
'***********************************************************
End Sub
Private Sub CmdItemScroll_Scroll()
    On Error Resume Next
    If Not (TblGridLivCodApuracaoVr.EOF) Then TblGridLivCodApuracaoVr.MoveFirst
    For A = 1 To CmdItemScroll.Value - 1
        If Not TblGridLivCodApuracaoVr.EOF Then TblGridLivCodApuracaoVr.MoveNext
    Next A
    If DBGridItem.Row < 0 Then TblGridLivCodApuracaoVr.MoveLast
    CmdItemDisp
End Sub
Private Sub CmdItemDisp()
   On Error Resume Next
    ColunaItemSel = DBGridItem.Columns(DBGridItem.SelStartCol).DataField
    CmdItem(2).ToolTipText = "Classificar por " + ColunaItemSel
    On Error Resume Next
    For A = 0 To 5
        TxtGridItem(A) = DBGridItem.Columns(A)
    Next A
End Sub
Private Sub DBGridItem_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaItemSel = DBGridItem.Columns(DBGridItem.SelStartCol).DataField
    CmdItem(2).ToolTipText = "Classificar por " + ColunaItemSel
    On Error Resume Next
    For A = 0 To 5
        TxtGridItem(A) = DBGridItem.Columns(A)
    Next A
    TxtGridItem(0).SetFocus
End Sub
Private Sub TxtGridItem_GotFocus(Index As Integer)
    If Index = 0 Then
        TxtGridItem(0).ToolTipText = "Sequencial automático - Branquear para sair"
        If (TxtGridItem(Index).Text = "" Or Val(TxtGridItem(Index).Text) = 0) Then
            SQL = "SELECT Max(Sequencia) FROM LivCodApuracaoVrTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons(0)) Then
                Sequencial = 1
            Else
                Sequencial = TblCons(0) + 1
            End If
            Set TblCons = Nothing
            TxtGridItem(0) = MFormat(Sequencial, "####")
            '----------------------------------------------------------------------------------
            SQL = "SELECT Max(Sequencia) FROM LivCodApuracaoVrTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblCons(0))) Then
                If Sequencia < TblCons(0) + 1 Then
                    Sequencia = TblCons(0) + 1
                    TxtGridItem(0) = MFormat(Sequencial, "####")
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
    TxtGridItem(Index).SelStart = 0
    TxtGridItem(Index).SelLength = Len(TxtGridItem(Index).Text)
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
    If Index = 1 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridItem(Index).Text = ""
            FocoPoint = True
            Set Foco = Me.TxtGridItem(Index)
            FrmGridLivCodApuracao.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridItem_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridItem(0).Text = "" Then CmdSpedOk.SetFocus: Exit Sub
        If Index = 1 Then TxtGridItem(3).SetFocus: Exit Sub
        If Index = 5 Then
            CmdItem(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
   If Index = 3 Then
        If KeyAscii = Asc("I") And TipoSel = "I" Then Exit Sub
        If KeyAscii < Asc("1") Or KeyAscii > Asc("6") Then KeyAscii = 0: Exit Sub
   End If
End Sub
Private Sub TxtGridItem_LostFocus(Index As Integer)
    Dim Masc(5) As String
    Masc(0) = "####"                    'Sequencia
    Masc(1) = ""                        'Codigo
    Masc(2) = ""                        'Nome
    Masc(3) = ""                        'Tipo
    Masc(4) = "99999999#,##"            'Valor
    Masc(5) = ""                        'Observacao
    TxtGridItem(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridItem(0).Text = "" And FocoPoint = False Then
        For A = 0 To 5
            TxtGridItem(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridItem(Index).Text) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridItem(Index): Mascara: TxtGridItem(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " LivCodApuracaoVrTmp.Sequencia As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " LivCodApuracaoVrTmp.Codigo As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " LivCodApuracao.Nome As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " LivCodApuracaoVrTmp.Tipo As " + DBGridItem.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " LivCodApuracaoVrTmp.Valor As " + DBGridItem.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " LivCodApuracaoVrTmp.Observacao As " + DBGridItem.Columns(5).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  LivCodApuracaoVrTmp" + " ," + Chr(13)
            SQL = SQL + " LivCodApuracao"
            SQL = SQL + " WHERE LivCodApuracaoVrTmp.Codigo = LivCodApuracao.Codigo " + Chr(13)
            SQL = SQL + " AND  LivCodApuracaoVrTmp.Sequencia = " + MSqlStr(TxtGridItem(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 5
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
        End If
        If Index = 1 Then
            Set TblCons = Nothing
            SQL = "SELECT * FROM LivCodApuracao " + Chr(13)
            SQL = SQL + "WHERE " + Chr(13)
            SQL = SQL + "Codigo = " + MSqlStr(TxtGridItem(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                MsgBox "Não Cadastrado", vbInformation, "Atenção !!!"
                TxtGridItem(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            Else
                TxtGridItem(2) = TblCons("Nome")
                TipoSel = MNull(TblCons("Status"))
                If TblCons("Status") = "I" Then
                    TxtGridItem(3) = "I"
                    TxtGridItem(4).SetFocus
                End If
            End If
        End If
        Set TblCons = Nothing
    End If
End Sub
Private Sub CmdResumo_Click()
    If RioLog <> "" Then
        SQL = " SELECT SUM (NVL (Pi.ValorSt,0)) AS St" + Chr(13)
        SQL = SQL + "   FROM   VendaPedidoItem  Pi" + Chr(13)
        SQL = SQL + " ,VendaPedido      P" + Chr(13)
        SQL = SQL + " ,CadTipoMovimento C" + Chr(13)
        SQL = SQL + "  WHERE Pi.Registro = P.Registro" + Chr(13)
        SQL = SQL + "    AND   P.TipoMovimento = C.Codigo" + Chr(13)
        SQL = SQL + "    AND   P.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + "    AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "    AND   C.LivrosIcms = 'X'" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtIcmsStRecolher = MFormat(TblCons("St"), "999999999999#,##")
        Set TblCons = Nothing
    End If
    DebitoEspecial = 0
    If EmpresaUF = "RJ" Then
        SQL = " SELECT SUM(A.Fcp) AS Fcp" + Chr(13)
        SQL = SQL + " FROM  (" + Chr(13)
        SQL = SQL + "        SELECT" + Chr(13)
        SQL = SQL + "        SUM(-NVL(I.Fecp,0)) AS Fcp" + Chr(13)
        SQL = SQL + "        FROM  EstGems G,EstGemsItem I" + Chr(13)
        SQL = SQL + "        WHERE G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "        AND G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + "        AND G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "        AND NVL(I.Fecp,0) > 0" + Chr(13)
        SQL = SQL + "        AND G.Tipomovimento in (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
        SQL = SQL + "        UNION ALL" + Chr(13)
        SQL = SQL + "        SELECT" + Chr(13)
        SQL = SQL + "        SUM(NVL(I.Fecp,0)) AS Fcp" + Chr(13)
        SQL = SQL + "        FROM   VendaPedido V,VendaPedidoItem I" + Chr(13)
        SQL = SQL + "        WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + "        AND V.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + "        AND V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "        AND NVL(I.Fecp,0) > 0" + Chr(13)
        SQL = SQL + "        AND V.SituacaoDocFiscal NOT IN ('02', '04', '05')" + Chr(13)
        SQL = SQL + "        AND V.Tipomovimento in (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
        SQL = SQL + "        UNION ALL" + Chr(13)
        SQL = SQL + "        SELECT" + Chr(13)
        SQL = SQL + "        SUM(NVL (I.Valor_Fcp,0)) AS Fcp" + Chr(13)
        SQL = SQL + "        FROM  VendaEcf V,VendaEcfCupomItem I, VendaEcfCupom C" + Chr(13)
        SQL = SQL + "        WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + "        AND I.Registro = C.Registro" + Chr(13)
        SQL = SQL + "        AND I.Cupom = C.Cupom" + Chr(13)
        SQL = SQL + "        AND V.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + "        AND V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "        AND NVL(I.Valor_Fcp,0) > 0" + Chr(13)
        SQL = SQL + "        AND C.Situacao = '00'" + Chr(13)
        SQL = SQL + "       ) A" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtDebitoEspecial = MFormat(TblCons("Fcp"), "999999999999#,##")
        Set TblCons = Nothing
    End If
    If EmpresaUF = "RO" Then
       TxtDebitoEspecial = TxtFcpSaida
    End If
    If EmpresaUF = "RS" Then
        '*****************************************************************************************************************************
        '********************************************* FECP **************************************************************************
        '*****************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " NVL (SUM (NVL (I.Fecp,0)) ,0) AS Fcp" + Chr(13)
        SQL = SQL + " FROM  VendaPedido V,VendaPedidoItem I" + Chr(13)
        SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   V.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND   SUBSTR (I.Cfop,2,3) <> '929'" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        FcpPedido = MVal(TblCons("Fcp"))
        Set TblCons = Nothing
        '*****************************************************************************************************************************
        SQL = "  SELECT" + Chr(13)
        SQL = SQL + " SUM(I.Valor_Fcp) AS Fcp" + Chr(13)
        SQL = SQL + " FROM  VendaEcf V,VendaEcfCupomItem I" + Chr(13)
        SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   V.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        FcpEcf = MVal(TblCons("Fcp"))
        Set TblCons = Nothing
        '*****************************************************************************************************************************
        TxtDebitoEspecial = MFormat(FcpPedido + FcpEcf, "999999999999#,##")
        TxtDebitoReceita = "1513"
    End If

    DebitoEspecial = MVal(TxtDebitoEspecial)
    FraResumo.Visible = True
    CmdP9.Visible = False
    TxtEmpMesAno = TblWorkEmp("Empresa") + "-" + Format(TblWorkEmp("Data"), "MMYY")
    CmdImportar_Click
    
    GravarResumo
    LerResumo
    TxtDebitoEspecial = MFormat(DebitoEspecial, "999999999999#,##")
    If DebitoEspecial <> 0 Then
       If MVal(TxtIcmsRecolher) > DebitoEspecial Then
            If EmpresaUF = "RO" Then
               TxtIcmsRecolher = MFormat(MVal(TxtIcmsRecolher), "999999999999#,##")
            Else
               TxtIcmsRecolher = MFormat(MVal(TxtIcmsRecolher) - DebitoEspecial, "999999999999#,##")
            End If
       End If
       TxtDebitoObrig = "006"
       TxtDebitoObrig.SetFocus
    Else
       TxtIcmsObrig.SetFocus
    End If
    
End Sub
Private Sub RemoveMenus()
  Dim hMenu As Long
  hMenu = GetSystemMenu(hwnd, False)
  DeleteMenu hMenu, 6, MF_BYPOSITION
End Sub
Private Sub CmdRetornar_Click()
    FraResumo.Visible = False
    CmdP9.Visible = True
End Sub
Private Sub TxtEmpMesAno_GotFocus()
    TxtEmpMesAno.SelStart = 0
    TxtEmpMesAno.SelLength = Len(TxtEmpMesAno)
    TxtEmpMesAno.BackColor = &H80000016
End Sub
Private Sub TxtEmpMesAno_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmpMesAno_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmpMesAno_LostFocus()
    TxtEmpMesAno.BackColor = &H80000005
    MensStatusBar ""
    If TxtEmpMesAno = "" Then Exit Sub
    TxtEmpMesAno = MFormat(TxtEmpMesAno, "##-####")
    LerResumo
End Sub
Private Sub TxtDebito_GotFocus()
    TxtDebito.SelStart = 0
    TxtDebito.SelLength = Len(TxtDebito)
    TxtDebito.BackColor = &H80000016
End Sub
Private Sub LerResumo()
    '****************************************************************************************************************************************************
    FcpSaidaRes = 0
    FcpEntradaRes = 0
    '****************************************************************************************************************************************************
    SQL = " SELECT COUNT(*)" + Chr(13)
    SQL = SQL + " FROM  LivCodApuracaoVrTmp" + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr("RJ050008")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) = 0 Then
        FcpSaidaRes = MVal(LblFcpSaidaZero)
        FcpEntradaRes = MVal(LblFcpEntradaZero)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************************************
    SQL = "SELECT * FROM LivResumoApuracao WHERE EmpMesAno = " + MSqlStr(TxtEmpMesAno)
    Set TblLivResumoApuracao = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivResumoApuracao.EOF) Then
        If Not (IsNull(TblLivResumoApuracao("EmpMesAno"))) Then TxtEmpMesAno = Trim(TblLivResumoApuracao("EmpMesAno")) Else TxtEmpMesAno = ""
        If Not (IsNull(TblLivResumoApuracao("Debito"))) Then TxtDebito = MFormat((TblLivResumoApuracao("Debito") + FcpSaidaRes), "999999999999#,##")
        If Not (IsNull(TblLivResumoApuracao("Debitodocfiscal"))) Then TxtDebitoDocFiscal = MFormat(TblLivResumoApuracao("Debitodocfiscal"), "999999999999#,##")
        If Not (IsNull(TblLivResumoApuracao("Debitoajuste"))) Then TxtDebitoAjuste = MFormat(TblLivResumoApuracao("Debitoajuste"), "999999999999#,##")
        If Not (IsNull(TblLivResumoApuracao("OutrosDebitoAjuste"))) Then TxtOutrosDebitoAjuste = MFormat(TblLivResumoApuracao("OutrosDebitoAjuste"), "999999999999#,##")
        If Not (IsNull(TblLivResumoApuracao("DebitoEspecial"))) Then TxtDebitoEspecial = MFormat(TblLivResumoApuracao("DebitoEspecial") + FcpSaidaRes - FcpEntradaRes, "999999999999#,##")
        If Not (IsNull(TblLivResumoApuracao("DebitoObrig"))) Then TxtDebitoObrig = MFormat(TblLivResumoApuracao("DebitoObrig"), "###")
        If Not (IsNull(TblLivResumoApuracao("DebitoVenc"))) Then TxtDebitoVenc = MFormat(TblLivResumoApuracao("DebitoVenc"), "##/##/####")
        If Not (IsNull(TblLivResumoApuracao("DebitoReceita"))) Then TxtDebitoReceita = TblLivResumoApuracao("DebitoReceita")
        If Not (IsNull(TblLivResumoApuracao("Creditoestorno"))) Then TxtCreditoEstorno = MFormat(TblLivResumoApuracao("Creditoestorno"), "999999999999#,##")
       'If Not (IsNull(TblLivResumoApuracao("Credito"))) Then TxtCredito = MFormat((TblLivResumoApuracao("Credito") + FcpEntradaRes) - TblLivResumoApuracao("Creditodocfiscal"), "999999999999#,##")
       'HIPERPINTO
        If Not (IsNull(TblLivResumoApuracao("Credito"))) Then TxtCredito = MFormat((TblLivResumoApuracao("Credito")) - TblLivResumoApuracao("Creditodocfiscal"), "999999999999#,##")
        If MVal(TxtCredito) < 0 Then TxtCredito = "0,00"
        If Not (IsNull(TblLivResumoApuracao("Creditodocfiscal"))) Then TxtCreditoDocFiscal = MFormat(TblLivResumoApuracao("Creditodocfiscal"), "999999999999#,##")
        If Not (IsNull(TblLivResumoApuracao("CreditoAjuste"))) Then TxtCreditoAjuste = MFormat(TblLivResumoApuracao("CreditoAjuste"), "999999999999#,##")
        If Not (IsNull(TblLivResumoApuracao("Debitoestorno"))) Then TxtDebitoEstorno = MFormat(TblLivResumoApuracao("Debitoestorno"), "999999999999#,##")
        If Not (IsNull(TblLivResumoApuracao("Saldoanterior"))) Then TxtSaldoAnterior = MFormat(TblLivResumoApuracao("Saldoanterior"), "999999999999#,##")
        If Not (IsNull(TblLivResumoApuracao("Saldodevedor"))) Then TxtSdoDevedor = MFormat(TblLivResumoApuracao("Saldodevedor"), "999999999999#,##")
        If Not (IsNull(TblLivResumoApuracao("Deducoes"))) Then TxtDeducoes = MFormat(TblLivResumoApuracao("Deducoes"), "999999999999#,##")
        If Not (IsNull(TblLivResumoApuracao("Icmsrecolher"))) Then TxtIcmsRecolher = MFormat(TblLivResumoApuracao("Icmsrecolher"), "999999999999#,##")
        If Not (IsNull(TblLivResumoApuracao("IcmsObrig"))) Then TxtIcmsObrig = MFormat(TblLivResumoApuracao("IcmsObrig"), "###")
        If Not (IsNull(TblLivResumoApuracao("IcmsVenc"))) Then TxtIcmsVenc = MFormat(TblLivResumoApuracao("IcmsVenc"), "##/##/####")
        If Not (IsNull(TblLivResumoApuracao("IcmsReceita"))) Then TxtIcmsReceita = TblLivResumoApuracao("IcmsReceita")
        If Not (IsNull(TblLivResumoApuracao("IcmsStrecolher"))) Then TxtIcmsStRecolher = MFormat(TblLivResumoApuracao("IcmsStrecolher"), "999999999999#,##")
        If Not (IsNull(TblLivResumoApuracao("IcmsStObrig"))) Then TxtIcmsStObrig = MFormat(TblLivResumoApuracao("IcmsStObrig"), "###")
        If Not (IsNull(TblLivResumoApuracao("IcmsStVenc"))) Then TxtIcmsStVenc = MFormat(TblLivResumoApuracao("IcmsStVenc"), "##/##/####")
        If Not (IsNull(TblLivResumoApuracao("IcmsStReceita"))) Then TxtIcmsStReceita = TblLivResumoApuracao("IcmsStReceita")
        If Not (IsNull(TblLivResumoApuracao("Saldocredor"))) Then TxtSdoCredor = MFormat(TblLivResumoApuracao("Saldocredor"), "999999999999#,##")
        If Not (IsNull(TblLivResumoApuracao("Valoresextra"))) Then TxtValoresextra = MFormat(TblLivResumoApuracao("Valoresextra"), "999999999999#,##")
    End If
    '****************************************************************************************************************************************************
    TxtIcmsObrig = "000"
    '****************************************************************************************************************************************************
    SQL = " SELECT COUNT(*)" + Chr(13)
    SQL = SQL + " FROM  LivCodApuracaoVrTmp" + Chr(13)
    SQL = SQL + " WHERE Codigo IN('RO050010')" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) = 0 Then
        TxtDebitoObrig = ""
        TxtDebitoEspecial = ""
    Else
        TxtDebitoObrig = "006"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************************************
End Sub
Private Sub TxtDebito_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebito_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDebito_LostFocus()
    TxtDebito.BackColor = &H80000005
    If Len(TxtDebito) <> 0 Then
        TxtDebito = MFormat(TxtDebito, "999999999999#,##")
    End If
End Sub
Private Sub TxtDebitodocfiscal_GotFocus()
    TxtDebitoDocFiscal.SelStart = 0
    TxtDebitoDocFiscal.SelLength = Len(TxtDebitoDocFiscal)
    TxtDebitoDocFiscal.BackColor = &H80000016
End Sub
Private Sub TxtDebitodocfiscal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebitodocfiscal_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDebitodocfiscal_LostFocus()
    TxtDebitoDocFiscal.BackColor = &H80000005
    If Len(TxtDebitoDocFiscal) <> 0 Then
        TxtDebitoDocFiscal = MFormat(TxtDebitoDocFiscal, "999999999999#,##")
    End If
End Sub
Private Sub TxtDebitoajuste_GotFocus()
    TxtDebitoAjuste.SelStart = 0
    TxtDebitoAjuste.SelLength = Len(TxtDebitoAjuste)
    TxtDebitoAjuste.BackColor = &H80000016
End Sub
Private Sub TxtDebitoajuste_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebitoajuste_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDebitoajuste_LostFocus()
    TxtDebitoAjuste.BackColor = &H80000005
    If Len(TxtDebitoAjuste) <> 0 Then
        TxtDebitoAjuste = MFormat(TxtDebitoAjuste, "999999999999#,##")
    End If
End Sub
Private Sub TxtOutrosDebitoAjuste_GotFocus()
    TxtOutrosDebitoAjuste.SelStart = 0
    TxtOutrosDebitoAjuste.SelLength = Len(TxtOutrosDebitoAjuste)
    TxtOutrosDebitoAjuste.BackColor = &H80000016
End Sub
Private Sub TxtOutrosDebitoAjuste_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOutrosDebitoAjuste_KeyPress(KeyAscii As Integer)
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
Private Sub TxtOutrosDebitoAjuste_LostFocus()
    TxtOutrosDebitoAjuste.BackColor = &H80000005
    If Len(TxtOutrosDebitoAjuste) <> 0 Then
        TxtOutrosDebitoAjuste = MFormat(TxtOutrosDebitoAjuste, "999999999999#,##")
    End If
End Sub
Private Sub TxtDebitoEspecial_Change()
    If Len(TxtDebitoEspecial) <> 0 Then
        LblObrig.Visible = True
        LblVencimento.Visible = True
        LblReceita.Visible = True
        TxtDebitoObrig.Visible = True
        TxtDebitoVenc.Visible = True
        TxtDebitoReceita.Visible = True
    End If
End Sub
Private Sub TxtDebitoEspecial_GotFocus()
    TxtDebitoEspecial.SelStart = 0
    TxtDebitoEspecial.SelLength = Len(TxtDebitoEspecial)
    TxtDebitoEspecial.BackColor = &H80000016
End Sub
Private Sub TxtDebitoEspecial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebitoEspecial_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDebitoEspecial_LostFocus()
    TxtDebitoEspecial.BackColor = &H80000005
    If Len(TxtDebitoEspecial) <> 0 Then
        TxtDebitoEspecial = MFormat(TxtDebitoEspecial, "999999999999#,##")
        LblObrig.Visible = True
        LblVencimento.Visible = True
        LblReceita.Visible = True
        TxtDebitoObrig.Visible = True
        TxtDebitoVenc.Visible = True
        TxtDebitoReceita.Visible = True
    End If
End Sub
Private Sub TxtDebitoObrig_GotFocus()
    TxtDebitoObrig.SelStart = 0
    TxtDebitoObrig.SelLength = Len(TxtDebitoObrig)
    TxtDebitoObrig.BackColor = &H80000016
End Sub
Private Sub TxtDebitoObrig_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebitoObrig_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDebitoObrig_LostFocus()
    TxtDebitoObrig.BackColor = &H80000005
End Sub
Private Sub TxtDebitoVenc_GotFocus()
    TxtDebitoVenc.SelStart = 0
    TxtDebitoVenc.SelLength = Len(TxtDebitoVenc)
    TxtDebitoVenc.BackColor = &H80000016
End Sub
Private Sub TxtDebitoVenc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebitoVenc_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDebitoVenc_LostFocus()
    TxtDebitoVenc.BackColor = &H80000005
    If Len(TxtDebitoVenc) <> 0 Then
        Set Foco = Me.TxtDebitoVenc
        MascTip = "##/##/####": MascCpo = TxtDebitoVenc: Mascara: TxtDebitoVenc = MascRet
    End If
End Sub
Private Sub TxtDebitoReceita_GotFocus()
    TxtDebitoReceita.SelStart = 0
    TxtDebitoReceita.SelLength = Len(TxtDebitoReceita)
    TxtDebitoReceita.BackColor = &H80000016
End Sub
Private Sub TxtDebitoReceita_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebitoReceita_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtDebitoReceita_LostFocus()
    TxtDebitoReceita.BackColor = &H80000005
    If Len(TxtDebitoReceita) <> 0 Then
        If Len(TxtDebitoReceita) = 0 Then TxtDebitoReceita.SetFocus
    End If
End Sub
Private Sub TxtCreditoestorno_GotFocus()
    TxtCreditoEstorno.SelStart = 0
    TxtCreditoEstorno.SelLength = Len(TxtCreditoEstorno)
    TxtCreditoEstorno.BackColor = &H80000016
End Sub
Private Sub TxtCreditoestorno_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditoestorno_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCreditoestorno_LostFocus()
    TxtCreditoEstorno.BackColor = &H80000005
    If Len(TxtCreditoEstorno) <> 0 Then
        TxtCreditoEstorno = MFormat(TxtCreditoEstorno, "999999999999#,##")
    End If
End Sub
Private Sub TxtCredito_GotFocus()
    TxtCredito.SelStart = 0
    TxtCredito.SelLength = Len(TxtCredito)
    TxtCredito.BackColor = &H80000016
End Sub
Private Sub TxtCredito_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCredito_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCredito_LostFocus()
    TxtCredito.BackColor = &H80000005
    If Len(TxtCredito) <> 0 Then
        TxtCredito = MFormat(TxtCredito, "999999999999#,##")
    End If
End Sub
Private Sub TxtCreditodocfiscal_GotFocus()
    TxtCreditoDocFiscal.SelStart = 0
    TxtCreditoDocFiscal.SelLength = Len(TxtCreditoDocFiscal)
    TxtCreditoDocFiscal.BackColor = &H80000016
End Sub
Private Sub TxtCreditodocfiscal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditodocfiscal_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCreditodocfiscal_LostFocus()
    TxtCreditoDocFiscal.BackColor = &H80000005
    If Len(TxtCreditoDocFiscal) <> 0 Then
        TxtCreditoDocFiscal = MFormat(TxtCreditoDocFiscal, "999999999999#,##")
    End If
End Sub
Private Sub TxtCreditoAjuste_GotFocus()
    TxtCreditoAjuste.SelStart = 0
    TxtCreditoAjuste.SelLength = Len(TxtCreditoAjuste)
    TxtCreditoAjuste.BackColor = &H80000016
End Sub
Private Sub TxtCreditoAjuste_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditoAjuste_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCreditoAjuste_LostFocus()
    TxtCreditoAjuste.BackColor = &H80000005
    If Len(TxtCreditoAjuste) <> 0 Then
        TxtCreditoAjuste = MFormat(TxtCreditoAjuste, "999999999999#,##")
    End If
End Sub
Private Sub TxtDebitoestorno_GotFocus()
    TxtDebitoEstorno.SelStart = 0
    TxtDebitoEstorno.SelLength = Len(TxtDebitoEstorno)
    TxtDebitoEstorno.BackColor = &H80000016
End Sub
Private Sub TxtDebitoestorno_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebitoestorno_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDebitoestorno_LostFocus()
    TxtDebitoEstorno.BackColor = &H80000005
    If Len(TxtDebitoEstorno) <> 0 Then
        TxtDebitoEstorno = MFormat(TxtDebitoEstorno, "999999999999#,##")
    End If
End Sub
Private Sub TxtSaldoanterior_GotFocus()
    TxtSaldoAnterior.SelStart = 0
    TxtSaldoAnterior.SelLength = Len(TxtSaldoAnterior)
    TxtSaldoAnterior.BackColor = &H80000016
End Sub
Private Sub TxtSaldoanterior_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSaldoanterior_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSaldoanterior_LostFocus()
    TxtSaldoAnterior.BackColor = &H80000005
    If Len(TxtSaldoAnterior) <> 0 Then
        TxtSaldoAnterior = MFormat(TxtSaldoAnterior, "999999999999#,##")
    End If
End Sub
Private Sub TxtSdoDevedor_GotFocus()
    TxtSdoDevedor.SelStart = 0
    TxtSdoDevedor.SelLength = Len(TxtSdoDevedor)
    TxtSdoDevedor.BackColor = &H80000016
End Sub
Private Sub TxtSdoDevedor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSdoDevedor_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSdoDevedor_LostFocus()
    TxtSdoDevedor.BackColor = &H80000005
    If Len(TxtSdoDevedor) <> 0 Then
        TxtSdoDevedor = MFormat(TxtSdoDevedor, "999999999999#,##")
    End If
End Sub
Private Sub TxtDeducoes_GotFocus()
    TxtDeducoes.SelStart = 0
    TxtDeducoes.SelLength = Len(TxtDeducoes)
    TxtDeducoes.BackColor = &H80000016
End Sub
Private Sub TxtDeducoes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDeducoes_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDeducoes_LostFocus()
    TxtDeducoes.BackColor = &H80000005
    If Len(TxtDeducoes) <> 0 Then
        TxtDeducoes = MFormat(TxtDeducoes, "999999999999#,##")
    End If
End Sub
Private Sub TxtIcmsRecolher_Change()
    If Len(TxtIcmsRecolher) <> 0 Then
        LblObrig.Visible = True
        LblVencimento.Visible = True
        LblReceita.Visible = True
        TxtIcmsObrig.Visible = True
        TxtIcmsVenc.Visible = True
        TxtIcmsReceita.Visible = True
    End If
End Sub
Private Sub TxtIcmsrecolher_GotFocus()
    TxtIcmsRecolher.SelStart = 0
    TxtIcmsRecolher.SelLength = Len(TxtIcmsRecolher)
    TxtIcmsRecolher.BackColor = &H80000016
End Sub
Private Sub TxtIcmsrecolher_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsrecolher_KeyPress(KeyAscii As Integer)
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
Private Sub TxtIcmsrecolher_LostFocus()
    TxtIcmsRecolher.BackColor = &H80000005
    If Len(TxtIcmsRecolher) <> 0 Then
        TxtIcmsRecolher = MFormat(TxtIcmsRecolher, "999999999999#,##")
        LblObrig.Visible = True
        LblVencimento.Visible = True
        LblReceita.Visible = True
        TxtIcmsObrig.Visible = True
        TxtIcmsVenc.Visible = True
        TxtIcmsReceita.Visible = True
    End If
End Sub
Private Sub TxtIcmsObrig_GotFocus()
    TxtIcmsObrig.SelStart = 0
    TxtIcmsObrig.SelLength = Len(TxtIcmsObrig)
    TxtIcmsObrig.BackColor = &H80000016
End Sub
Private Sub TxtIcmsObrig_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsObrig_KeyPress(KeyAscii As Integer)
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
Private Sub TxtIcmsObrig_LostFocus()
    TxtIcmsObrig.BackColor = &H80000005
End Sub
Private Sub TxtIcmsVenc_GotFocus()
    TxtIcmsVenc.SelStart = 0
    TxtIcmsVenc.SelLength = Len(TxtIcmsVenc)
    TxtIcmsVenc.BackColor = &H80000016
End Sub
Private Sub TxtIcmsVenc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsVenc_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcmsVenc_LostFocus()
    TxtIcmsVenc.BackColor = &H80000005
    If Len(TxtIcmsVenc) <> 0 Then
        Set Foco = Me.TxtIcmsVenc
        MascTip = "##/##/####": MascCpo = TxtIcmsVenc: Mascara: TxtIcmsVenc = MascRet
    End If
End Sub
Private Sub TxtIcmsReceita_GotFocus()
    TxtIcmsReceita.SelStart = 0
    TxtIcmsReceita.SelLength = Len(TxtIcmsReceita)
    TxtIcmsReceita.BackColor = &H80000016
End Sub
Private Sub TxtIcmsReceita_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsReceita_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtIcmsReceita_LostFocus()
    TxtIcmsReceita.BackColor = &H80000005
    If Len(TxtIcmsReceita) <> 0 Then
        If Len(TxtIcmsReceita) = 0 Then TxtIcmsReceita.SetFocus
    End If
End Sub
'*********************************************************************************************************************************
'************************************************* ICMS ST RECOLHER **************************************************************
'*********************************************************************************************************************************
Private Sub TxtIcmsStrecolher_GotFocus()
    TxtIcmsStRecolher.SelStart = 0
    TxtIcmsStRecolher.SelLength = Len(TxtIcmsStRecolher)
    TxtIcmsStRecolher.BackColor = &H80000016
End Sub
Private Sub TxtIcmsStrecolher_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsStrecolher_KeyPress(KeyAscii As Integer)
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
Private Sub TxtIcmsStrecolher_LostFocus()
    TxtIcmsStRecolher.BackColor = &H80000005
    TxtIcmsStRecolher = MFormat(TxtIcmsStRecolher, "999999999999#,##")
End Sub
'*********************************************************************************************************************************
Private Sub TxtIcmsStObrig_GotFocus()
    TxtIcmsStObrig.SelStart = 0
    TxtIcmsStObrig.SelLength = Len(TxtIcmsStObrig)
    TxtIcmsStObrig.BackColor = &H80000016
End Sub
Private Sub TxtIcmsStObrig_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsStObrig_KeyPress(KeyAscii As Integer)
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
Private Sub TxtIcmsStObrig_LostFocus()
    TxtIcmsStObrig.BackColor = &H80000005
End Sub
'*********************************************************************************************************************************
Private Sub TxtIcmsStVenc_GotFocus()
    TxtIcmsStVenc.SelStart = 0
    TxtIcmsStVenc.SelLength = Len(TxtIcmsStVenc)
    TxtIcmsStVenc.BackColor = &H80000016
End Sub
Private Sub TxtIcmsStVenc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsStVenc_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcmsStVenc_LostFocus()
    TxtIcmsStVenc.BackColor = &H80000005
    If Len(TxtIcmsStVenc) <> 0 Then
        Set Foco = Me.TxtIcmsStVenc
        MascTip = "##/##/####": MascCpo = TxtIcmsStVenc: Mascara: TxtIcmsStVenc = MascRet
    End If
End Sub
'*********************************************************************************************************************************
Private Sub TxtIcmsStReceita_GotFocus()
    TxtIcmsStReceita.SelStart = 0
    TxtIcmsStReceita.SelLength = Len(TxtIcmsStReceita)
    TxtIcmsStReceita.BackColor = &H80000016
End Sub
Private Sub TxtIcmsStReceita_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsStReceita_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtIcmsStReceita_LostFocus()
    TxtIcmsStReceita.BackColor = &H80000005
    If Len(TxtIcmsStReceita) <> 0 Then
        If Len(TxtIcmsStReceita) = 0 Then TxtIcmsStReceita.SetFocus
    End If
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub TxtSaldoCredor_GotFocus()
    TxtSaldoCredor.SelStart = 0
    TxtSaldoCredor.SelLength = Len(TxtSaldoCredor)
    TxtSaldoCredor.BackColor = &H80000016
End Sub
Private Sub TxtSaldoCredor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSaldoCredor_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSaldoCredor_LostFocus()
    TxtSaldoCredor.BackColor = &H80000005
    If Len(TxtSaldoCredor) <> 0 Then
        TxtSaldoCredor = MFormat(TxtSaldoCredor, "999999999999#,##")
    End If
End Sub
Private Sub TxtValoresextra_GotFocus()
    TxtValoresextra.SelStart = 0
    TxtValoresextra.SelLength = Len(TxtValoresextra)
    TxtValoresextra.BackColor = &H80000016
End Sub
Private Sub TxtValoresextra_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValoresextra_KeyPress(KeyAscii As Integer)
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
Private Sub TxtValoresextra_LostFocus()
    TxtValoresextra.BackColor = &H80000005
    If Len(TxtValoresextra) <> 0 Then
        TxtValoresextra = MFormat(TxtValoresextra, "999999999999#,##")
    End If
End Sub
Private Sub CmdImportar_Click()
    If TxtEmpMesAno = "" Then Exit Sub
    '****************************************************************************************************************************************************
    Empresa = Left(TxtEmpMesAno, 2)
    Data = Right(TxtEmpMesAno, 4)
    '****************************************************************************************************************************************************
    SQL = " SELECT * FROM LivSaldoApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Data)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    DebitoDocFiscal# = 0
    DebitoAjuste# = 0
    OutrosDebitoAjuste# = 0
    CreditoDocFiscal# = 0
    CreditoAjuste# = 0
    EstornoDebito# = 0
    EstornoDebitoRO# = 0
    If Not (TblCons.EOF) Then
        If EmpresaUF = "RO" Then
            SQL = " SELECT SUM(Valor) FROM LivCodApuracaoVrTmp" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + Chr(13)
            SQL = SQL + " AND   MesAno = " + MSqlStr(Data) + Chr(13)
            SQL = SQL + " AND   Codigo = " + MSqlStr("RO20000004") + Chr(13)
            SQL = SQL + " AND   Tipo = " + MSqlStr("3") + Chr(13)
            Set TblConsEst = AbreTabela.SqlSELECT(SQL)
            EstornoDebito# = MVal(TblConsEst(0))
            EstornoDebitoRO# = MVal(TblConsEst(0))
            Set TblConsEst = Nothing
           'OutrosDebitoAjuste# = EstornoDebito#
            CreditoAjuste# = -EstornoDebito#
        End If
        Debito# = MVal(TblCons("TotalDebito")) + MVal(TblCons("DeducaoTot"))
        If Left(TblCons("NomeOutDebitos1"), 4) = "C197" Then DebitoDocFiscal# = DebitoDocFiscal# + MVal(TblCons("OutrosDebitos1"))
        If Left(TblCons("NomeOutDebitos2"), 4) = "C197" Then DebitoDocFiscal# = DebitoDocFiscal# + MVal(TblCons("OutrosDebitos2"))
        If Left(TblCons("NomeOutDebitos3"), 4) = "C197" Then DebitoDocFiscal# = DebitoDocFiscal# + MVal(TblCons("OutrosDebitos3"))
        If Left(TblCons("NomeOutDebitos4"), 4) = "C197" Then DebitoDocFiscal# = DebitoDocFiscal# + MVal(TblCons("OutrosDebitos4"))
        If Left(TblCons("NomeOutDebitos5"), 4) = "C197" Then DebitoDocFiscal# = DebitoDocFiscal# + MVal(TblCons("OutrosDebitos5"))
        If Left(TblCons("NomeOutDebitos6"), 4) = "C197" Then DebitoDocFiscal# = DebitoDocFiscal# + MVal(TblCons("OutrosDebitos6"))
        '*************************************************************************************************************************
        If Left(TblCons("NomeOutDebitos1"), 4) <> "C197" Then DebitoAjuste# = DebitoAjuste# + MVal(TblCons("OutrosDebitos1"))
        If Left(TblCons("NomeOutDebitos2"), 4) <> "C197" Then DebitoAjuste# = DebitoAjuste# + MVal(TblCons("OutrosDebitos2"))
        If Left(TblCons("NomeOutDebitos3"), 4) <> "C197" Then DebitoAjuste# = DebitoAjuste# + MVal(TblCons("OutrosDebitos3"))
        If Left(TblCons("NomeOutDebitos4"), 4) <> "C197" Then DebitoAjuste# = DebitoAjuste# + MVal(TblCons("OutrosDebitos4"))
        If Left(TblCons("NomeOutDebitos5"), 4) <> "C197" Then DebitoAjuste# = DebitoAjuste# + MVal(TblCons("OutrosDebitos5"))
        If Left(TblCons("NomeOutDebitos6"), 4) <> "C197" Then DebitoAjuste# = DebitoAjuste# + MVal(TblCons("OutrosDebitos6"))
        '*************************************************************************************************************************
        OutrosDebitoAjuste# = OutrosDebitoAjuste# + MVal(TblCons("ValorIcmsDifal"))
        '*************************************************************************************************************************
        DebitoEspecial# = MVal(TblCons("DebitosEspeciaisTot"))
        CreditoEstorno# = MVal(TblCons("EstornoCreditosTot"))
        Credito# = MVal(TblCons("TotalCredito")) - MVal(TblCons("ImpostoEntSimplesIcms")) - MVal(TblCons("AjOutrosCreditos")) + EstornoDebito#
        CreditoDocFiscal# = CreditoDocFiscal# + MVal(TblCons("ImpostoEntSimplesIcms")) + MVal(TblCons("AjOutrosCreditos"))
        If Left(TblCons("NomeOutCreditos1"), 4) = "C197" Then CreditoDocFiscal# = CreditoDocFiscal# + MVal(TblCons("OutrosCreditos1"))
        If Left(TblCons("NomeOutCreditos2"), 4) = "C197" Then CreditoDocFiscal# = CreditoDocFiscal# + MVal(TblCons("OutrosCreditos2"))
        If Left(TblCons("NomeOutCreditos3"), 4) = "C197" Then CreditoDocFiscal# = CreditoDocFiscal# + MVal(TblCons("OutrosCreditos3"))
        If Left(TblCons("NomeOutCreditos4"), 4) = "C197" Then CreditoDocFiscal# = CreditoDocFiscal# + MVal(TblCons("OutrosCreditos4"))
        If Left(TblCons("NomeOutCreditos5"), 4) = "C197" Then CreditoDocFiscal# = CreditoDocFiscal# + MVal(TblCons("OutrosCreditos5"))
        If Left(TblCons("NomeOutCreditos6"), 4) = "C197" Then CreditoDocFiscal# = CreditoDocFiscal# + MVal(TblCons("OutrosCreditos6"))
        '**************************************************************************************************************************
        If Left(TblCons("NomeOutCreditos1"), 4) <> "C197" Then CreditoAjuste# = CreditoAjuste# + MVal(TblCons("OutrosCreditos1"))
        If Left(TblCons("NomeOutCreditos2"), 4) <> "C197" Then CreditoAjuste# = CreditoAjuste# + MVal(TblCons("OutrosCreditos2"))
        If Left(TblCons("NomeOutCreditos3"), 4) <> "C197" Then CreditoAjuste# = CreditoAjuste# + MVal(TblCons("OutrosCreditos3"))
        If Left(TblCons("NomeOutCreditos4"), 4) <> "C197" Then CreditoAjuste# = CreditoAjuste# + MVal(TblCons("OutrosCreditos4"))
        If Left(TblCons("NomeOutCreditos5"), 4) <> "C197" Then CreditoAjuste# = CreditoAjuste# + MVal(TblCons("OutrosCreditos5"))
        If Left(TblCons("NomeOutCreditos6"), 4) <> "C197" Then CreditoAjuste# = CreditoAjuste# + MVal(TblCons("OutrosCreditos6"))
        '**************************************************************************************************************************
        DebitoEstorno# = MVal(TblCons("EstornoDebitosTot"))
        '**************************************************************************************************************************
        'Busca Saldo Credor do Mês Anterior
        SQL = "SELECT SaldoCredor FROM LivSaldoApu " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND MesAno = " + MSqlStr(MDataAnt(TblWorkEmp("Data")))
        Set TblConsSaldoCredorAnt = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsSaldoCredorAnt.EOF) Then
            SaldoAnterior# = TblConsSaldoCredorAnt("SaldoCredor")
        End If
        '**************************************************************************************************************************
        SaldoDevedor# = MVal(TblCons("SaldoDevedor")) + MVal(TblCons("DeducaoTot"))
        Deducoes# = MVal(TblCons("DeducaoTot"))
        IcmsRecolher# = SaldoDevedor# - Deducoes#
        SaldoCredor# = MVal(TblCons("SaldoCredor"))
        ValoresExtra# = 0
        '**************************************************************************************************************************
    Else
        Debito# = 0
        DebitoDocFiscal# = 0
        DebitoAjuste# = 0
        OutrosDebitoAjuste# = 0
        DebitoEspecial# = 0
        CreditoEstorno# = 0
        Credito# = 0
        CreditoDocFiscal# = 0
        CreditoAjuste# = 0
        DebitoEstorno# = 0
        SaldoAnterior# = 0
        SaldoDevedor# = 0
        Deducoes# = 0
        IcmsRecolher# = 0
        SaldoCredor# = 0
        ValoresExtra# = 0
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************************************
    TxtDebito = PFormat(Debito#, "999999999#,##")
    TxtDebitoDocFiscal = PFormat(DebitoDocFiscal#, "999999999#,##")
    TxtDebitoAjuste = PFormat(DebitoAjuste#, "999999999#,##")
    TxtOutrosDebitoAjuste = PFormat(OutrosDebitoAjuste#, "999999999#,##")
    TxtDebitoEspecial = PFormat(DebitoEspecial#, "999999999#,##")
    TxtCreditoEstorno = PFormat(CreditoEstorno#, "999999999#,##")
    TxtCredito = PFormat(Credito#, "999999999#,##")
    TxtCreditoDocFiscal = PFormat(CreditoDocFiscal + EstornoDebito#, "999999999#,##")
    TxtCreditoAjuste = PFormat(CreditoAjuste#, "999999999#,##")
    TxtDebitoEstorno = PFormat(DebitoEstorno#, "999999999#,##")
    TxtSaldoAnterior = PFormat(SaldoAnterior#, "999999999#,##")
    TxtSdoDevedor = PFormat(SaldoDevedor#, "999999999#,##")
    TxtDeducoes = PFormat(Deducoes#, "999999999#,##")
    TxtIcmsRecolher = PFormat(IcmsRecolher#, "999999999#,##")
    TxtSdoCredor = PFormat(SaldoCredor#, "999999999#,##")
    TxtValoresextra = PFormat(ValoresExtra#, "999999999#,##")
    '****************************************************************************************************************************************************
    '****************************************************************************************************************************************************
End Sub
Private Sub GravarResumo()
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "EmpMesAno": CpoTxt(NCpo) = TxtEmpMesAno: CpoMas(NCpo) = "##-####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Debito": CpoTxt(NCpo) = TxtDebito: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoDocFiscal": CpoTxt(NCpo) = TxtDebitoDocFiscal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoAjuste": CpoTxt(NCpo) = TxtDebitoAjuste: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "OutrosDebitoAjuste": CpoTxt(NCpo) = TxtOutrosDebitoAjuste: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoEspecial": CpoTxt(NCpo) = TxtDebitoEspecial: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoObrig": CpoTxt(NCpo) = TxtDebitoObrig: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoVenc": CpoTxt(NCpo) = TxtDebitoVenc: CpoMas(NCpo) = "##/##/####"
   'NCpo = NCpo + 1: Cpo(NCpo) = "DebitoReceita": CpoTxt(NCpo) = TxtDebitoReceita: CpoMas(NCpo) = "9999##-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoReceita": CpoTxt(NCpo) = TxtDebitoReceita: CpoMas(NCpo) = "A8"
    NCpo = NCpo + 1: Cpo(NCpo) = "CreditoEstorno": CpoTxt(NCpo) = TxtCreditoEstorno: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Credito": CpoTxt(NCpo) = TxtCredito: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CreditoDocFiscal": CpoTxt(NCpo) = TxtCreditoDocFiscal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CreditoAjuste": CpoTxt(NCpo) = TxtCreditoAjuste: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoEstorno": CpoTxt(NCpo) = TxtDebitoEstorno: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "SaldoAnterior": CpoTxt(NCpo) = TxtSaldoAnterior: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "SaldoDevedor": CpoTxt(NCpo) = TxtSdoDevedor: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Deducoes": CpoTxt(NCpo) = TxtDeducoes: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsRecolher": CpoTxt(NCpo) = TxtIcmsRecolher: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsObrig": CpoTxt(NCpo) = TxtIcmsObrig: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsVenc": CpoTxt(NCpo) = TxtIcmsVenc: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsReceita": CpoTxt(NCpo) = TxtIcmsReceita: CpoMas(NCpo) = "A8"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsStRecolher": CpoTxt(NCpo) = TxtIcmsStRecolher: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsStObrig": CpoTxt(NCpo) = TxtIcmsStObrig: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsStVenc": CpoTxt(NCpo) = TxtIcmsStVenc: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsStReceita": CpoTxt(NCpo) = TxtIcmsStReceita: CpoMas(NCpo) = "A8"
    NCpo = NCpo + 1: Cpo(NCpo) = "SaldoCredor": CpoTxt(NCpo) = TxtSdoCredor: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValoresExtra": CpoTxt(NCpo) = TxtValoresextra: CpoMas(NCpo) = "999999999999#.##"
    SQL = "DELETE LivResumoApuracao WHERE EmpMesAno = " + MSqlStr(TxtEmpMesAno)
    AbreTabela.SqlSELECT (SQL)
    SQL = "INSERT INTO LivResumoApuracao(" + Chr(13)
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
    '*************************************************************************************************************
    SaldoCredorTransportar = MVal(Trim(TxtSaldoCredor))
    If MVal(TxtIcmsRecolher) = 0 Then
        SQL = "UPDATE LivSaldoApu set SaldoCredorAnt = " + MSqlNum(SaldoCredorTransportar) + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        Set TblConsSaldoCredorAnt = AbreTabela.SqlSELECT(SQL)
    Else
        SQL = "UPDATE LivSaldoApu set SaldoCredorAnt = 0" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        Set TblConsSaldoCredorAnt = AbreTabela.SqlSELECT(SQL)
    End If
    '*************************************************************************************************************
End Sub
Private Sub CmdGravar_Click()
    If TxtIcmsRecolher = "" Then TxtIcmsRecolher.SetFocus: Exit Sub
    If TxtIcmsObrig = "" Then TxtIcmsObrig.SetFocus: Exit Sub
    If TxtIcmsVenc = "" Then TxtIcmsVenc.SetFocus: Exit Sub
    If TxtIcmsReceita = "" Then TxtIcmsReceita.SetFocus: Exit Sub
    If MVal(TxtDebitoEspecial) <> 0 And TxtDebitoVenc = "" Then TxtDebitoVenc.SetFocus: Exit Sub
    If MVal(TxtDebitoEspecial) <> 0 And TxtDebitoReceita = "" Then TxtDebitoReceita.SetFocus: Exit Sub
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "EmpMesAno": CpoTxt(NCpo) = TxtEmpMesAno: CpoMas(NCpo) = "##-####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Debito": CpoTxt(NCpo) = TxtDebito: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoDocFiscal": CpoTxt(NCpo) = TxtDebitoDocFiscal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoAjuste": CpoTxt(NCpo) = TxtDebitoAjuste: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "OutrosDebitoAjuste": CpoTxt(NCpo) = TxtOutrosDebitoAjuste: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoEspecial": CpoTxt(NCpo) = TxtDebitoEspecial: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoObrig": CpoTxt(NCpo) = TxtDebitoObrig: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoVenc": CpoTxt(NCpo) = TxtDebitoVenc: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoReceita": CpoTxt(NCpo) = TxtDebitoReceita: CpoMas(NCpo) = "A8"
    NCpo = NCpo + 1: Cpo(NCpo) = "CreditoEstorno": CpoTxt(NCpo) = TxtCreditoEstorno: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Credito": CpoTxt(NCpo) = TxtCredito: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CreditoDocFiscal": CpoTxt(NCpo) = TxtCreditoDocFiscal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CreditoAjuste": CpoTxt(NCpo) = TxtCreditoAjuste: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoEstorno": CpoTxt(NCpo) = TxtDebitoEstorno: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "SaldoAnterior": CpoTxt(NCpo) = TxtSaldoAnterior: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "SaldoDevedor": CpoTxt(NCpo) = TxtSdoDevedor: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Deducoes": CpoTxt(NCpo) = TxtDeducoes: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsRecolher": CpoTxt(NCpo) = TxtIcmsRecolher: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsObrig": CpoTxt(NCpo) = TxtIcmsObrig: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsVenc": CpoTxt(NCpo) = TxtIcmsVenc: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsReceita": CpoTxt(NCpo) = TxtIcmsReceita: CpoMas(NCpo) = "A8"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsStRecolher": CpoTxt(NCpo) = TxtIcmsStRecolher: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsStObrig": CpoTxt(NCpo) = TxtIcmsStObrig: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsStVenc": CpoTxt(NCpo) = TxtIcmsStVenc: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsStReceita": CpoTxt(NCpo) = TxtIcmsStReceita: CpoMas(NCpo) = "A8"
    NCpo = NCpo + 1: Cpo(NCpo) = "SaldoCredor": CpoTxt(NCpo) = TxtSdoCredor: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValoresExtra": CpoTxt(NCpo) = TxtValoresextra: CpoMas(NCpo) = "999999999999#.##"
    SQL = "DELETE LivResumoApuracao WHERE EmpMesAno = " + MSqlStr(TxtEmpMesAno)
    AbreTabela.SqlSELECT (SQL)
    SQL = "INSERT INTO LivResumoApuracao(" + Chr(13)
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
    '*************************************************************************************************************
    SaldoCredorTransportar = MVal(Trim(TxtSaldoCredor))
    If MVal(TxtIcmsRecolher) = 0 Then
        SQL = "UPDATE LivSaldoApu set SaldoCredorAnt = " + MSqlNum(SaldoCredorTransportar) + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        Set TblConsSaldoCredorAnt = AbreTabela.SqlSELECT(SQL)
    Else
        SQL = "UPDATE LivSaldoApu set SaldoCredorAnt = 0" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        Set TblConsSaldoCredorAnt = AbreTabela.SqlSELECT(SQL)
    End If
    '*************************************************************************************************************
    Me.Hide
    MsgBox "Gravado com Sucesso !!!", vbInformation, "Atenção !!!"
    Me.Show: DoEvents
    '*************************************************************************************************************
    StatusBotao = 0
    Unload Me
    '*************************************************************************************************************
End Sub
Private Sub TxtDocumento_GotFocus()
    TxtDocumento.SelStart = 0
    TxtDocumento.SelLength = Len(TxtDocumento)
    TxtDocumento.BackColor = &H80000016
End Sub
Private Sub TxtDocumento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDocumento_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub

End Sub
Private Sub TxtDocumento_LostFocus()
    TxtDocumento.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtProcesso_GotFocus()
    TxtProcesso.SelStart = 0
    TxtProcesso.SelLength = Len(TxtProcesso)
    TxtProcesso.BackColor = &H80000016
End Sub
Private Sub TxtProcesso_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtProcesso_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProcesso_LostFocus()
    TxtProcesso.BackColor = &H80000005
End Sub
Private Sub TxtOrigem_GotFocus()
    TxtOrigem.SelStart = 0
    TxtOrigem.SelLength = Len(TxtOrigem)
    TxtOrigem.BackColor = &H80000016
End Sub
Private Sub TxtOrigem_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOrigem_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOrigem_LostFocus()
    TxtOrigem.BackColor = &H80000005
End Sub
Private Sub TxtDescricao_GotFocus()
    TxtDescricao.SelStart = 0
    TxtDescricao.SelLength = Len(TxtDescricao)
    TxtDescricao.BackColor = &H80000016
End Sub
Private Sub TxtDescricao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDescricao_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDescricao_LostFocus()
    TxtDescricao.BackColor = &H80000005
End Sub
Private Sub TxtComplemento_GotFocus()
    TxtComplemento.SelStart = 0
    TxtComplemento.SelLength = Len(TxtComplemento)
    TxtComplemento.BackColor = &H80000016
End Sub
Private Sub TxtComplemento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtComplemento_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtComplemento_LostFocus()
    TxtComplemento.BackColor = &H80000005
End Sub
Private Sub TxtParticipante_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtParticipante.SelStart = 0
    TxtParticipante.SelLength = Len(TxtParticipante)
    TxtParticipante.BackColor = &H80000016
End Sub
Private Sub TxtParticipante_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtParticipante = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtParticipante
        FrmGridCadFornecedor.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtParticipante_KeyPress(KeyAscii As Integer)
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
Private Sub TxtParticipante_LostFocus()
    TxtParticipante.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtParticipante) <> 0 Then
        TxtParticipante = MFormat(TxtParticipante, "#####-#")
        DescricaoParticipante
    End If
End Sub
Private Sub DescricaoParticipante()
    If TxtParticipante = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadFornecedor WHERE Codigo = " + MSqlStr(TxtParticipante)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblParticipanteDescricao.Caption = TblCons("Nome")
    Else
        LblParticipanteDescricao.Caption = ""
        If TxtParticipante <> "" Then
            MsgBox "Participante (Fornecedor) Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtParticipante = ""
            TxtParticipante.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtModelo_GotFocus()
    TxtModelo.SelStart = 0
    TxtModelo.SelLength = Len(TxtModelo)
    TxtModelo.BackColor = &H80000016
End Sub
Private Sub TxtModelo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtModelo_KeyPress(KeyAscii As Integer)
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
    MensStatusBar ""
End Sub
Private Sub TxtSerie_GotFocus()
    TxtSerie.SelStart = 0
    TxtSerie.SelLength = Len(TxtSerie)
    TxtSerie.BackColor = &H80000016
End Sub
Private Sub TxtSerie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSerie_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSerie_LostFocus()
    TxtSerie.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtSubserie_GotFocus()
    TxtSubserie.SelStart = 0
    TxtSubserie.SelLength = Len(TxtSubserie)
    TxtSubserie.BackColor = &H80000016
End Sub
Private Sub TxtSubserie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSubserie_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSubserie_LostFocus()
    TxtSubserie.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtDocumentoFiscal_GotFocus()
    TxtDocumentoFiscal.SelStart = 0
    TxtDocumentoFiscal.SelLength = Len(TxtDocumentoFiscal)
    TxtDocumentoFiscal.BackColor = &H80000016
End Sub
Private Sub TxtDocumentoFiscal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDocumentoFiscal_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDocumentoFiscal_LostFocus()
    TxtDocumentoFiscal.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtDocumentoFiscal) <> 0 Then
        TxtDocumentoFiscal = MFormat(TxtDocumentoFiscal, "{#########}")
    End If
End Sub
Private Sub TxtChaveDoc_GotFocus()
    TxtChaveDoc.SelStart = 0
    TxtChaveDoc.SelLength = Len(TxtChaveDoc)
    TxtChaveDoc.BackColor = &H80000016
End Sub
Private Sub TxtChaveDoc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtChaveDoc_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtChaveDoc_LostFocus()
    TxtChaveDoc.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtChaveDoc) <> 0 Then
        TxtChaveDoc = MFormat(TxtChaveDoc, "{" + String(44, "#") + "}")
    End If
End Sub
Private Sub TxtData_GotFocus()
    If TxtCodigo <> "" And (TxtData = "" Or Val(TxtData) = 0) Then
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
Private Sub TxtItem_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtItem.SelStart = 0
    TxtItem.SelLength = Len(TxtItem)
    TxtItem.BackColor = &H80000016
End Sub
Private Sub TxtItem_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtItem = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtItem
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtItem_KeyPress(KeyAscii As Integer)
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
Private Sub TxtItem_LostFocus()
    TxtItem.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtItem) <> 0 Then
        TxtItem = MFormat(TxtItem, "#####-#")
        DescricaoItem
    End If
End Sub
Private Sub DescricaoItem()
    If TxtItem = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadProduto WHERE Codigo = " + MSqlStr(TxtItem)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblItemDescricao.Caption = TblCons("Nome")
    Else
        LblItemDescricao.Caption = ""
        If TxtItem <> "" Then
            MsgBox "Item Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtItem = ""
            TxtItem.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtValor_GotFocus()
    TxtValor.SelStart = 0
    TxtValor.SelLength = Len(TxtValor)
    TxtValor.BackColor = &H80000016
End Sub
Private Sub TxtValor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValor_KeyPress(KeyAscii As Integer)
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
Private Sub TxtValor_LostFocus()
    TxtValor.BackColor = &H80000005
    If Len(TxtValor) <> 0 Then
        TxtValor = MFormat(TxtValor, "999999999999#,##")
    End If
End Sub
Private Sub CmdE112Ok_Click()
        If EmpresaUF = "RO" Then
            If TxtDocumento = "" Then TxtDocumento.SetFocus: Exit Sub
        Else
            If TxtParticipante = "" Then TxtParticipante.SetFocus: Exit Sub
            If TxtModelo = "" Then TxtModelo.SetFocus: Exit Sub
            If TxtDocumentoFiscal = "" Then TxtDocumentoFiscal.SetFocus: Exit Sub
            If TxtChaveDoc = "" And CDate(TblWorkEmp("Data")) >= CDate("01/01/2017") Then TxtChaveDoc.SetFocus: Exit Sub
            If TxtData = "" Then TxtData.SetFocus: Exit Sub
            If TxtItem = "" Then TxtItem.SetFocus: Exit Sub
            If MVal(TxtValor) = 0 Then TxtValor.SetFocus: Exit Sub
        End If
        '------------------------------------------------------------------------------------
        SQL = " INSERT INTO LivCodApuracaoVrE112 (" + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " MesAno," + Chr(13)
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + " Documento," + Chr(13)
        SQL = SQL + " Processo," + Chr(13)
        SQL = SQL + " Origem," + Chr(13)
        SQL = SQL + " Descricao," + Chr(13)
        SQL = SQL + " Complemento)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + "," + Chr(13)
        SQL = SQL + MSqlStr(Codigo) + "," + Chr(13)
        SQL = SQL + MSqlStr(TxtDocumento) + "," + Chr(13)
        SQL = SQL + MSqlStr(TxtProcesso) + "," + Chr(13)
        SQL = SQL + MSqlStr(TxtOrigem) + "," + Chr(13)
        SQL = SQL + MSqlStr(TxtDescricao) + "," + Chr(13)
        SQL = SQL + MSqlStr(TxtComplemento) + ")"
        AbreTabela.SqlSELECT (SQL)
        '------------------------------------------------------------------------------------
        SQL = " INSERT INTO LivCodApuracaoVrE113 (" + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " MesAno," + Chr(13)
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + " Participante," + Chr(13)
        SQL = SQL + " Modelo," + Chr(13)
        SQL = SQL + " Serie," + Chr(13)
        SQL = SQL + " Subserie," + Chr(13)
        SQL = SQL + " Documento," + Chr(13)
        SQL = SQL + " ChaveDoc," + Chr(13)
        SQL = SQL + " Data," + Chr(13)
        SQL = SQL + " Item," + Chr(13)
        SQL = SQL + " Valor)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + "," + Chr(13)
        SQL = SQL + MSqlStr(Codigo) + "," + Chr(13)
        SQL = SQL + MSqlStr(TxtParticipante) + "," + Chr(13)
        SQL = SQL + MSqlStr(TxtModelo) + "," + Chr(13)
        SQL = SQL + MSqlStr(TxtSerie) + "," + Chr(13)
        SQL = SQL + MSqlStr(TxtSubserie) + "," + Chr(13)
        SQL = SQL + MSqlStr(TxtDocumentoFiscal) + "," + Chr(13)
        SQL = SQL + MSqlStr(TxtChaveDoc) + "," + Chr(13)
        SQL = SQL + MSqlDat(TxtData) + "," + Chr(13)
        SQL = SQL + MSqlStr(TxtItem) + "," + Chr(13)
        SQL = SQL + MSqlNum(TxtValor) + ")"
        AbreTabela.SqlSELECT (SQL)
        '------------------------------------------------------------------------------------
        FraE112.Visible = False
        CmdSped.Visible = True
        CmdSpedE115.Visible = True
        CmdFiltrar.Visible = True
        CmdImpOk.Visible = True
        CmdP9.Visible = True
        CmdImpCancel.Visible = True
End Sub
Private Sub CmdE112Cancel_Click()
    Msg = MsgBox("Se SAIR e não GRAVAR o lançamento será excluido." + Chr(13) + Chr(13) + "Deseja realmente excluir este lançamento ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
    If Msg = vbYes Then
        FraE112.Visible = False
        TxtDocumento = ""
        TxtProcesso = ""
        TxtOrigem = ""
        TxtDescricao = ""
        TxtComplemento = ""
        TxtParticipante = ""
        TxtModelo = ""
        TxtSerie = ""
        TxtSubserie = ""
        TxtDocumentoFiscal = ""
        TxtData = ""
        TxtItem = ""
        TxtValor = ""
        LblParticipanteDescricao = ""
        LblItemDescricao = ""
        TxtGridItem(0).SetFocus
     Else
        CmdE112Ok_Click
     End If
End Sub
Private Sub CmdSpedE115_Sair_Click()
    '***********************************************************
    For A = 0 To 3
        TxtGridE115(A) = ""
    Next A
    '*************** E115 ***************************************
    SQL = "DELETE LivCodApuracaoE115 " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '***********************************************************
    SQL = "INSERT INTO LivCodApuracaoE115 " + Chr(13)
    SQL = SQL + " SELECT * FROM LivCodApuracaoE115Tmp" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '***********************************************************
    Fra_E115.Visible = False
    '***********************************************************
End Sub
Private Sub Soma_st_ipi()
        Dim vr_outras As Double
        Dim vr_ipi As Double
        Dim vr_st As Double
        Dim tblcons2 As Recordset
        Dim sqlv As String
        Dim tblcons3 As Recordset
        Dim sqlv2 As String
        Dim sqlv3 As String
        
        '************************************** ENTRADAS **************************************
        vr_outras = 0
        vr_ipi = 0
        vr_st = 0
        sqlv = "SELECT * FROM T" + UsuarioCodigo + "_LivSaldoApuCfopRel WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        Set tblcons2 = AbreTabela.SqlSELECT(sqlv)
        If Not (tblcons2.EOF) Then
            Do While Not tblcons2.EOF
           
                vr_outras = 0
                vr_outras = CDbl(tblcons2("OUTRASENT"))
                sqlv2 = "select sum(icmsst) AS IcmsSt, sum(impostoipi) AS ImpostoIpi FROM Liventradaapu where Cfop = " + AspTip + tblcons2("CFOP") + AspTip
                sqlv2 = sqlv2 + "AND empresa = " + AspTip + tblcons2("Empresa") + AspTip + Chr(13)
                sqlv2 = sqlv2 + "AND DataEntrada BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("data")))
                
                    Set tblcons3 = AbreTabela.SqlSELECT(sqlv2)
                    If IsNull(tblcons3("ImpostoIpi")) = True Then
                        vr_ipi = 0
                    Else
                        vr_ipi = CDbl(tblcons3("ImpostoIpi"))
                    End If
                    If IsNull(tblcons3("IcmsSt")) = True Then
                        vr_st = 0
                    Else
                        vr_st = CDbl(tblcons3("IcmsSt"))
                    End If
                    
                    
                    Set tblcons3 = Nothing
                vr_outras = vr_outras + vr_ipi + vr_st
                
                sqlv3 = "UPDATE T" + UsuarioCodigo + "_LivSaldoApuCfopRel SET Outrasent = " + MSqlNum(vr_outras)
                sqlv3 = sqlv3 + " WHERE Cfop = " + AspTip + tblcons2("CFOP") + AspTip
                sqlv3 = sqlv3 + " AND Empresa = " + AspTip + tblcons2("Empresa") + AspTip
                AbreTabela.SqlSELECT (sqlv3)
                vr_ipi = 0
                vr_st = 0
    
            
                tblcons2.MoveNext
            Loop
        End If
        Set tblcons2 = Nothing
        
        '************************************** ENTRADAS CFOP/UF**************************************
        vr_outras = 0
        vr_ipi = 0
        vr_st = 0
        sqlv = "SELECT * FROM T" + UsuarioCodigo + "_LivSaldoApuCfopUfRel WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        Set tblcons2 = AbreTabela.SqlSELECT(sqlv)
        If Not (tblcons2.EOF) Then
            Do While Not tblcons2.EOF
            
                vr_outras = 0
                vr_outras = CDbl(tblcons2("OUTRASENT"))
                sqlv2 = " Select SUM(icmsst) AS IcmsSt, sum(impostoipi) AS ImpostoIpi FROM LiventradaApu where Cfop = " + MSqlStr(tblcons2("CFOP")) + Chr(13)
                sqlv2 = sqlv2 + " AND Uf = " + MSqlStr(tblcons2("Uf")) + Chr(13)
                sqlv2 = sqlv2 + " AND empresa = " + AspTip + tblcons2("Empresa") + AspTip + Chr(13)
                sqlv2 = sqlv2 + " AND DataEntrada BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("data")))
                
                Set tblcons3 = AbreTabela.SqlSELECT(sqlv2)
                If IsNull(tblcons3("ImpostoIpi")) = True Then
                    vr_ipi = 0
                Else
                    vr_ipi = CDbl(tblcons3("ImpostoIpi"))
                End If
                If IsNull(tblcons3("IcmsSt")) = True Then
                    vr_st = 0
                Else
                    vr_st = CDbl(tblcons3("IcmsSt"))
                End If
                
                Set tblcons3 = Nothing
                vr_outras = vr_outras + vr_ipi + vr_st
                
                sqlv3 = "UPDATE T" + UsuarioCodigo + "_LivSaldoApuCfopUfRel SET Outrasent = " + MSqlNum(vr_outras)
                sqlv3 = sqlv3 + " WHERE Cfop = " + AspTip + tblcons2("CFOP") + AspTip
                sqlv3 = sqlv3 + " AND Uf = " + MSqlStr(tblcons2("Uf")) + Chr(13)
                sqlv3 = sqlv3 + " AND Empresa = " + AspTip + tblcons2("Empresa") + AspTip
                AbreTabela.SqlSELECT (sqlv3)
                vr_ipi = 0
                vr_st = 0
            
                tblcons2.MoveNext
            Loop
        End If
        Set tblcons2 = Nothing
        
        '*************************************** SAÍDAS ***********************************
        vr_outras = 0
        vr_ipi = 0
        vr_st = 0
        sqlv = "SELECT * FROM T" + UsuarioCodigo + "_LivSaldoApuCfopRel WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        Set tblcons2 = AbreTabela.SqlSELECT(sqlv)
        If Not (tblcons2.EOF) Then
            Do While Not tblcons2.EOF
    
            
                If tblcons2("CFOP") <> "5405" Then
                    vr_outras = 0
                    vr_outras = CDbl(tblcons2("OUTRASSAI"))
                    sqlv2 = "select sum(icmsst) AS IcmsSt, sum(impostoipi) AS ImpostoIpi FROM Livsaidaapu where Cfop = " + AspTip + tblcons2("CFOP") + AspTip
                    sqlv2 = sqlv2 + "AND empresa = " + AspTip + tblcons2("Empresa") + AspTip + Chr(13)
                    sqlv2 = sqlv2 + "AND DataEmissao BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("data")))
                        
                    Set tblcons3 = AbreTabela.SqlSELECT(sqlv2)
                    If IsNull(tblcons3("ImpostoIpi")) = True Then
                        vr_ipi = 0
                    Else
                        vr_ipi = CDbl(tblcons3("ImpostoIpi"))
                    End If
                    If IsNull(tblcons3("IcmsSt")) = True Then
                        vr_st = 0
                    Else
                        vr_st = CDbl(tblcons3("IcmsSt"))
                    End If
                            
                            
                    Set tblcons3 = Nothing
                    vr_outras = vr_outras + vr_ipi + vr_st
                    
                    sqlv3 = "UPDATE T" + UsuarioCodigo + "_LivSaldoApuCfopRel SET Outrassai = " + MSqlNum(vr_outras)
                    sqlv3 = sqlv3 + " WHERE Cfop = " + AspTip + tblcons2("CFOP") + AspTip
                    sqlv3 = sqlv3 + " AND Empresa = " + AspTip + tblcons2("Empresa") + AspTip
                    AbreTabela.SqlSELECT (sqlv3)
                    vr_ipi = 0
                    vr_st = 0
                End If
                tblcons2.MoveNext
            Loop
        End If
        Set tblcons2 = Nothing
        
        '*************************************** SAÍDAS CFOP/UF***********************************
        
        vr_outras = 0
        vr_ipi = 0
        vr_st = 0
        sqlv = "SELECT * FROM T" + UsuarioCodigo + "_LivSaldoApuCfopUfRel WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        Set tblcons2 = AbreTabela.SqlSELECT(sqlv)
        If Not (tblcons2.EOF) Then
            Do While Not tblcons2.EOF
    
            
                If tblcons2("CFOP") <> "5405" Then
                    vr_outras = 0
                    vr_outras = CDbl(tblcons2("OUTRASSAI"))
                    sqlv2 = "select sum(icmsst) AS IcmsSt, sum(impostoipi) AS ImpostoIpi FROM Livsaidaapu where Cfop = " + AspTip + tblcons2("CFOP") + AspTip
                    sqlv2 = sqlv2 + " AND empresa = " + AspTip + tblcons2("Empresa") + AspTip + Chr(13)
                    sqlv2 = sqlv2 + " AND Uf=" + MSqlStr(tblcons2("Uf")) + Chr(13)
                    sqlv2 = sqlv2 + " AND DataEmissao BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("data")))
                        
                    Set tblcons3 = AbreTabela.SqlSELECT(sqlv2)
                    If IsNull(tblcons3("ImpostoIpi")) = True Then
                        vr_ipi = 0
                    Else
                        vr_ipi = CDbl(tblcons3("ImpostoIpi"))
                    End If
                    If IsNull(tblcons3("IcmsSt")) = True Then
                        vr_st = 0
                    Else
                        vr_st = CDbl(tblcons3("IcmsSt"))
                    End If
                            
                            
                    Set tblcons3 = Nothing
                    vr_outras = vr_outras + vr_ipi + vr_st
                    
                    sqlv3 = "UPDATE T" + UsuarioCodigo + "_LivSaldoApuCfopUfRel SET Outrassai = " + MSqlNum(vr_outras)
                    sqlv3 = sqlv3 + " WHERE Cfop = " + AspTip + tblcons2("CFOP") + AspTip
                    sqlv3 = sqlv3 + " AND Uf=" + MSqlStr(tblcons2("Uf")) + Chr(13)
                    sqlv3 = sqlv3 + " AND Empresa = " + AspTip + tblcons2("Empresa") + AspTip
                    AbreTabela.SqlSELECT (sqlv3)
                    
                    vr_ipi = 0
                    vr_st = 0
                End If
                tblcons2.MoveNext
            Loop
        End If
        Set tblcons2 = Nothing

End Sub
Private Sub Soma_st_ipi_uf()
        Dim vr_outras As Double
        Dim vr_ipi As Double
        Dim vr_st As Double
        Dim tblcons2 As Recordset
        Dim sqlv As String
        Dim tblcons3 As Recordset
        Dim sqlv2 As String
        Dim sqlv3 As String
        
        '*************************************** ENTRADAS *****************************************
        
        
        vr_outras = 0
        vr_ipi = 0
        vr_st = 0
        sqlv = "SELECT * FROM T" + UsuarioCodigo + "_LivSaldoApualufrel WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        Set tblcons2 = AbreTabela.SqlSELECT(sqlv)
        If Not (tblcons2.EOF) Then
            Do While Not tblcons2.EOF
    
            vr_outras = 0
            vr_outras = CDbl(tblcons2("OUTRASENT"))
                sqlv2 = "select sum(icmsst) AS IcmsSt, sum(impostoipi) AS ImpostoIpi FROM Liventradaapu where UF = " + AspTip + tblcons2("UF") + AspTip
                sqlv2 = sqlv2 + "AND empresa = " + AspTip + tblcons2("Empresa") + AspTip + Chr(13)
                sqlv2 = sqlv2 + "AND DataEntrada BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("data")))
                
                    Set tblcons3 = AbreTabela.SqlSELECT(sqlv2)
                    If IsNull(tblcons3("ImpostoIpi")) = True Then
                    vr_ipi = 0
                    Else
                    vr_ipi = CDbl(tblcons3("ImpostoIpi"))
                    End If
                    If IsNull(tblcons3("IcmsSt")) = True Then
                    vr_st = 0
                    Else
                    vr_st = CDbl(tblcons3("IcmsSt"))
                    End If
                    
                    
                    Set tblcons3 = Nothing
                vr_outras = vr_outras + vr_ipi + vr_st
                
                sqlv3 = "UPDATE T" + UsuarioCodigo + "_LivSaldoApualufrel SET Outrasent = " + MSqlNum(vr_outras)
                sqlv3 = sqlv3 + " WHERE UF = " + AspTip + tblcons2("UF") + AspTip
                sqlv3 = sqlv3 + " AND Empresa = " + AspTip + tblcons2("Empresa") + AspTip
                AbreTabela.SqlSELECT (sqlv3)
                vr_ipi = 0
                vr_st = 0
                tblcons2.MoveNext
            Loop
        End If
        Set tblcons2 = Nothing
        
        '******************************************* SAIDAS ***************************************
        
        vr_outras = 0
        vr_ipi = 0
        vr_st = 0
        sqlv = "SELECT * FROM T" + UsuarioCodigo + "_LivSaldoApualufrel WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        Set tblcons2 = AbreTabela.SqlSELECT(sqlv)
        If Not (tblcons2.EOF) Then
            Do While Not tblcons2.EOF
    
            vr_outras = 0
            vr_outras = CDbl(tblcons2("OUTRASSAI"))
                sqlv2 = "select sum(icmsst) AS IcmsSt, sum(impostoipi) AS ImpostoIpi FROM LivSaidaapu where UF = " + AspTip + tblcons2("UF") + AspTip
                sqlv2 = sqlv2 + "AND empresa = " + AspTip + tblcons2("Empresa") + AspTip + Chr(13)
                sqlv2 = sqlv2 + "AND SUBSTR(Cfop,2,3) <> '405' " + Chr(13)
                sqlv2 = sqlv2 + "AND Dataemissao BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("data")))
                
                    Set tblcons3 = AbreTabela.SqlSELECT(sqlv2)
                    If IsNull(tblcons3("ImpostoIpi")) = True Then
                    vr_ipi = 0
                    Else
                    vr_ipi = CDbl(tblcons3("ImpostoIpi"))
                    End If
                    If IsNull(tblcons3("IcmsSt")) = True Then
                    vr_st = 0
                    Else
                    vr_st = CDbl(tblcons3("IcmsSt"))
                    End If
                    
                    
                    Set tblcons3 = Nothing
                vr_outras = vr_outras + vr_ipi + vr_st
                
                sqlv3 = "UPDATE T" + UsuarioCodigo + "_LivSaldoApualufrel SET OutrasSai = " + MSqlNum(vr_outras)
                sqlv3 = sqlv3 + " WHERE UF = " + AspTip + tblcons2("UF") + AspTip
                sqlv3 = sqlv3 + " AND Empresa = " + AspTip + tblcons2("Empresa") + AspTip
                AbreTabela.SqlSELECT (sqlv3)
                vr_ipi = 0
                vr_st = 0
                
    
            tblcons2.MoveNext
            Loop
        End If
        Set tblcons2 = Nothing
End Sub
Private Sub Soma_FecpSt()
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivApuSomaTmp"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivApuSomaTmp" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa          VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " Cfop             VARCHAR2(4) ," + Chr(13)
    SQL = SQL + " Uf               VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " Aliquota         NUMBER(10,3)," + Chr(13)
    SQL = SQL + " Fecp             NUMBER(16,4) " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX IX_LivApuSomaTmp_Emp  ON " + "T" + UsuarioCodigo + "_LivApuSomaTmp (Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivApuSomaTmp" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " G.Empresa                  AS Empresa       ," + Chr(13)
    SQL = SQL + " G.Cfop                     AS Cfop          ," + Chr(13)
    SQL = SQL + " C.Uf                       AS Uf            ," + Chr(13)
    SQL = SQL + " CASE WHEN NVL(I.FecpSt,0) = 0" + Chr(13)
    SQL = SQL + "           THEN I.Icms      " + Chr(13)
    SQL = SQL + "           ELSE I.Icms + 2  " + Chr(13)
    SQL = SQL + " END  AS Aliquota      ," + Chr(13)
    SQL = SQL + " SUM(NVL(I.Fecp,0))         AS Fecp      " + Chr(13)
    SQL = SQL + " FROM   EstGems         G," + Chr(13)
    SQL = SQL + "        EstGemsItem     I," + Chr(13)
    SQL = SQL + "        CadFornecedor   F," + Chr(13)
    SQL = SQL + "        Cep             C " + Chr(13)
    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + " AND   F.Cep = C.Codigo" + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(DatMin) + " AND   " + MSqlDat(DatMax) + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN ('1','2')" + Chr(13)
    SQL = SQL + " AND   G.RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   G.ConferidoOk IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   G.Documento IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEspecie NOT IN ('CE','CT')" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEspecie IN (SELECT Codigo FROM CobDocTipo WHERE Fiscal IS NOT NULL)" + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms IS NOT NULL)" + Chr(13)
    SQL = SQL + " AND   G.ChaveNfe IS NOT NULL " + Chr(13)
    SQL = SQL + " GROUP BY " + Chr(13)
    SQL = SQL + " G.Empresa         ," + Chr(13)
    SQL = SQL + " G.Cfop            ," + Chr(13)
    SQL = SQL + " C.Uf              ," + Chr(13)
    SQL = SQL + " I.Icms            ," + Chr(13)
    SQL = SQL + " NVL(I.FecpSt,0)    " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivApuSomaTmp" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " V.Empresa                  AS Empresa       ," + Chr(13)
    SQL = SQL + " I.Cfop                     AS Cfop          ," + Chr(13)
    SQL = SQL + " C.Uf                       AS Uf            ," + Chr(13)
    SQL = SQL + " I.Icms                     AS Aliquota      ," + Chr(13)
    SQL = SQL + " SUM(NVL(I.Fecp,0))         AS Fecp           " + Chr(13)
    SQL = SQL + " FROM   VendaPedido     V," + Chr(13)
    SQL = SQL + "        VendaPedidoItem I," + Chr(13)
    SQL = SQL + "        CadDestinatario D," + Chr(13)
    SQL = SQL + "        Cep             C " + Chr(13)
    SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   V.Destinatario = D.Codigo" + Chr(13)
    SQL = SQL + " AND   D.Cep = C.Codigo" + Chr(13)
    SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   V.DataPedido BETWEEN " + MSqlDat(DatMin) + " AND   " + MSqlDat(DatMax) + Chr(13)
    SQL = SQL + " AND   V.EntSai IN ('S')" + Chr(13)
    SQL = SQL + " AND   V.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   V.CanceladoOk IS NULL" + Chr(13)
    SQL = SQL + " AND   SUBSTR(V.Cfop,2,3) <> '929'" + Chr(13)
    SQL = SQL + " AND   V.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms IS NOT NULL)" + Chr(13)
    SQL = SQL + " GROUP BY " + Chr(13)
    SQL = SQL + " V.Empresa         ," + Chr(13)
    SQL = SQL + " I.Cfop            ," + Chr(13)
    SQL = SQL + " C.Uf            ," + Chr(13)
    SQL = SQL + " I.Icms             " + Chr(13)
    SQL = SQL + " UNION ALL          " + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " V.Empresa                  AS Empresa       ," + Chr(13)
    SQL = SQL + " I.Cfop                     AS Cfop          ," + Chr(13)
    SQL = SQL + " " + MSqlStr(EmpresaUF) + " AS Uf            ," + Chr(13)
    SQL = SQL + " I.Aliquota                 AS Aliquota      ," + Chr(13)
    SQL = SQL + " SUM(NVL(I.Valor_Fcp,0))    AS Fecp           " + Chr(13)
    SQL = SQL + " FROM   VendaEcf          V," + Chr(13)
    SQL = SQL + "        VendaEcfCupomItem I " + Chr(13)
    SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   V.Data BETWEEN " + MSqlDat(DatMin) + " AND   " + MSqlDat(DatMax) + Chr(13)
    SQL = SQL + " GROUP BY " + Chr(13)
    SQL = SQL + " V.Empresa         ," + Chr(13)
    SQL = SQL + " I.Cfop            ," + Chr(13)
    SQL = SQL + " I.Aliquota         " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " SELECT Cfop,SUM(Fecp) AS Fecp" + Chr(13)
    SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivApuSomaTmp" + Chr(13)
    SQL = SQL + " WHERE Cfop >= '5000'" + Chr(13)
    SQL = SQL + " GROUP BY  Cfop" + Chr(13)
    SQL = SQL + " ORDER BY  Cfop"
    Set TblConsImp = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsImp.EOF) Then
        TblConsImp.MoveFirst
        While Not (TblConsImp.EOF)
            SQL = " UPDATE T" + UsuarioCodigo + "_LivSaldoApuCfopRel SET " + Chr(13)
            If Mid(TblConsImp("Cfop"), 1, 1) <= "1" Then
               'SQL = SQL + " ImpostoEnt = NVL (ImpostoEnt,0)  + " + MSqlNum(TblConsImp("Fecp")) + Chr(13)
                SQL = SQL + " ImpostoEnt = NVL (ImpostoEnt,0)  + 0" + Chr(13)
            Else
                SQL = SQL + " ImpostoSai = NVL (ImpostoSai,0)  + " + MSqlNum(TblConsImp("Fecp")) + Chr(13)
            End If
            SQL = SQL + " WHERE Cfop = " + MSqlStr(TblConsImp("Cfop"))
            AbreTabela.SqlSELECT (SQL)
            TblConsImp.MoveNext
        Wend
    End If
    Set TblConsImp = Nothing
    '*****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " CASE WHEN SUBSTR(Cfop,1,1) <='3'" + Chr(13)
    SQL = SQL + "           THEN 'E'" + Chr(13)
    SQL = SQL + "           ELSE 'S'" + Chr(13)
    SQL = SQL + " END AS EntSai," + Chr(13)
    SQL = SQL + " Uf," + Chr(13)
    SQL = SQL + " SUM(Fecp) AS Fecp" + Chr(13)
    SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivApuSomaTmp" + Chr(13)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " CASE WHEN SUBSTR(Cfop,1,1) <='3'" + Chr(13)
    SQL = SQL + "           THEN 'E'" + Chr(13)
    SQL = SQL + "           ELSE 'S'" + Chr(13)
    SQL = SQL + " END," + Chr(13)
    SQL = SQL + " Uf" + Chr(13)
    Set TblConsImp = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsImp.EOF) Then
        TblConsImp.MoveFirst
        While Not (TblConsImp.EOF)
            SQL = " UPDATE T" + UsuarioCodigo + "_LivSaldoApuAlUfRel SET " + Chr(13)
            If TblConsImp("EntSai") = "E" Then
              'SQL = SQL + " ImpostoEnt = NVL (ImpostoEnt,0)  + " + MSqlNum(TblConsImp("Fecp")) + Chr(13)
               SQL = SQL + " ImpostoEnt = NVL (ImpostoEnt,0)  + 0" + Chr(13)
            Else
                SQL = SQL + " ImpostoSai = NVL (ImpostoSai,0)  + " + MSqlNum(TblConsImp("Fecp")) + Chr(13)
            End If
            SQL = SQL + " WHERE Uf = " + MSqlStr(TblConsImp("Uf"))
            AbreTabela.SqlSELECT (SQL)
            TblConsImp.MoveNext
        Wend
    End If
    Set TblConsImp = Nothing
    '*****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " CASE WHEN SUBSTR(Cfop,1,1) <='3'" + Chr(13)
    SQL = SQL + "           THEN 'E'" + Chr(13)
    SQL = SQL + "           ELSE 'S'" + Chr(13)
    SQL = SQL + " END AS EntSai," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " Uf," + Chr(13)
    SQL = SQL + " SUM(Fecp) AS Fecp" + Chr(13)
    SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivApuSomaTmp" + Chr(13)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " CASE WHEN SUBSTR(Cfop,1,1) <='3'" + Chr(13)
    SQL = SQL + "           THEN 'E'" + Chr(13)
    SQL = SQL + "           ELSE 'S'" + Chr(13)
    SQL = SQL + " END," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " Uf" + Chr(13)
    Set TblConsImp = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsImp.EOF) Then
        TblConsImp.MoveFirst
        While Not (TblConsImp.EOF)
            SQL = " UPDATE T" + UsuarioCodigo + "_LivSaldoApuCfopUfRel SET " + Chr(13)
            If TblConsImp("EntSai") = "E" Then
              'SQL = SQL + " ImpostoEnt = NVL (ImpostoEnt,0)  + " + MSqlNum(TblConsImp("Fecp")) + Chr(13)
               SQL = SQL + " ImpostoEnt = NVL (ImpostoEnt,0)  + 0" + Chr(13)
            Else
                SQL = SQL + " ImpostoSai = NVL (ImpostoSai,0)  + " + MSqlNum(TblConsImp("Fecp")) + Chr(13)
            End If
            SQL = SQL + " WHERE Uf = " + MSqlStr(TblConsImp("Uf"))
            SQL = SQL + " AND   Cfop = " + MSqlStr(TblConsImp("Cfop"))
            AbreTabela.SqlSELECT (SQL)
            TblConsImp.MoveNext
        Wend
    End If
    Set TblConsImp = Nothing
    '*****************************************************************************************************************************
End Sub
Private Sub Relatorios()
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Tit = Left("Titulo" + Space(40), 40) + "NomedoRpt"
    If Not (ArquivExiste(Arq)) Then
        Open Arq For Output As #1
        Print #1, Tit
        Close #1
    End If
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        WW = UCase(WW)
        If Len(WW) > 0 Then
            Nome = Trim(Left(WW, 40))
            Rpt = UCase(Trim(Mid(WW, 41)))
            Rpt = Replace(Rpt, UCase(".Rpt"), "")
            If (ArquivExiste(CaminhoRelatorio + Rpt + ".Rpt")) Then
                ListaRelatorio.AddItem (Left(UCase(Nome) + Space(40), 40) + UCase(Rpt))
            End If
        End If
    Wend
    Close #1
End Sub
Private Sub ImprimeRelatorio()
    '****************************************************************************************************************************
    Empresa = TblWorkEmp("Empresa")
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Me.Caption = "Limpando Tabelas ..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE  T" + UsuarioCodigo + "_LivSaldoApuRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE  T" + UsuarioCodigo + "_LivSaldoApuAliqRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE  T" + UsuarioCodigo + "_LivSaldoApuAlUfRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE  T" + UsuarioCodigo + "_LivSaldoApuCfopRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE  T" + UsuarioCodigo + "_LivSaldoApuCfopUfRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE T" + UsuarioCodigo + "_LivSaldoApuRel"
    SQL = SQL + " AS SELECT * FROM LivSaldoApu WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE T" + UsuarioCodigo + "_LivSaldoApuRel SET " + Chr(13)
    SQL = SQL + " AjOutrosCreditos = AjOutrosCreditos-AjOutrosCreditosPresumido"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE T" + UsuarioCodigo + "_LivSaldoApuRel SET " + Chr(13)
    SQL = SQL + " ImpostoEntIcms = ImpostoEntIcms-ImpostoEntSimplesIcms"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
        SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuRel ADD FecpDebito NUMERIC(16,4)"
    Else
        SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuRel ADD (FecpDebito NUMBER(16,4))"
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE T" + UsuarioCodigo + "_LivSaldoApuRel SET " + Chr(13)
    SQL = SQL + " FecpDebito = " + MSqlNum(LblFcpSaidaZero)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
        SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuRel ADD FecpCredito NUMERIC(16,4)"
    Else
        SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuRel ADD (FecpCredito NUMBER(16,4))"
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE T" + UsuarioCodigo + "_LivSaldoApuRel SET " + Chr(13)
    SQL = SQL + " FecpCredito = " + MSqlNum(LblFcpEntradaZero)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE T" + UsuarioCodigo + "_LivSaldoApuRel SET " + Chr(13)
    SQL = SQL + " ImpostoENtIcms = ImpostoENtIcms - FecpCredito"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE T" + UsuarioCodigo + "_LivSaldoApuRel SET " + Chr(13)
    SQL = SQL + " SaldoDevedor = SaldoDevedor - " + MSqlNum(MVal(LblFcpSaidaZero) - MVal(LblFcpEntradaZero))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE T" + UsuarioCodigo + "_LivSaldoApuAliqRel"
    SQL = SQL + " AS SELECT * FROM LivSaldoApuAliq WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE T" + UsuarioCodigo + "_LivSaldoApuAlUfRel"
    SQL = SQL + " AS SELECT * FROM LivSaldoApuAlUf WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE T" + UsuarioCodigo + "_LivSaldoApuCfopRel"
    SQL = SQL + " AS SELECT * FROM LivSaldoApuCfop WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE T" + UsuarioCodigo + "_LivSaldoApuCfopUfRel"
    SQL = SQL + " AS SELECT * FROM LivSaldoApuCfopUf WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Totalizando St e Ipi por Cfop ..."
    '****************************************************************************************************************************
    Call Soma_st_ipi
    '****************************************************************************************************************************
    Me.Caption = "Totalizando St e Ipi por UF ..."
    '****************************************************************************************************************************
    Call Soma_st_ipi_uf
    '****************************************************************************************************************************
    Me.Caption = "Totalizando FecpSt"
    '****************************************************************************************************************************
    Call Soma_FecpSt
    '****************************************************************************************************************************
    Me.Caption = "Ajustando Saldos..."
    '****************************************************************************************************************************
    Call Acerta_LivSaldoApuRel
    '****************************************************************************************************************************
    Me.Caption = "Analisando Arquivos ..."
    '****************************************************************************************************************************
    If ChkSuprirStIpi.Value = 1 Then
        '****************************************************************************************************************************
        If UsuarioBanco = "PG" Then
            SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuCfopRel ADD IcmsSt NUMERIC(16,4)"
        Else
            SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuCfopRel ADD (IcmsSt NUMBER(16,4))"
        End If
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        If UsuarioBanco = "PG" Then
            SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuCfopRel ADD Ipi NUMERIC(16,4)"
        Else
            SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuCfopRel ADD (Ipi NUMBER(16,4))"
        End If
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        If UsuarioBanco = "PG" Then
            SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuCfopRel ADD IcmsSt NUMERIC(16,4)"
        Else
            SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuCfopRel ADD (IcmsSt NUMBER(16,4))"
        End If
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        
        '****************************************************************************************************************************
        If UsuarioBanco = "PG" Then
            SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuCfopUfRel ADD Ipi NUMERIC(16,4)"
        Else
            SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuCfopUfRel ADD (Ipi NUMBER(16,4))"
        End If
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        If UsuarioBanco = "PG" Then
            SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuAlUfRel ADD IcmsSt NUMERIC(16,4)"
        Else
            SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuAlUfRel ADD (IcmsSt NUMBER(16,4))"
        End If
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        If UsuarioBanco = "PG" Then
            SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuAlUfRel ADD IcmsSt NUMERIC(16,4)"
        Else
            SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuAlUfRel ADD (IcmsSt NUMBER(16,4))"
        End If
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        If UsuarioBanco = "PG" Then
            SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuAlUfRel ADD Ipi NUMERIC(16,4)"
        Else
            SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuAlUfRel ADD (Ipi NUMBER(16,4))"
        End If
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " SELECT C.Uf,I.Cfop,I.Icms,SUM (I.Valor_Ipi) AS Ipi,SUM (I.ValorIcms_St) AS ValorSt" + Chr(13)
        SQL = SQL + " FROM   VendaPedido P,VendaPedidoItem I,CADDESTINATARIO D,Cep C " + Chr(13)
        SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   P.Destinatario = D.Codigo" + Chr(13)
        SQL = SQL + " AND   D.Cep = C.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   P.DataPedido BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND   " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND   P.EntSai = 'S'" + Chr(13)
        SQL = SQL + " AND    (I.Valor_Ipi<>0 OR I.ValorIcms_St<>0)" + Chr(13)
        SQL = SQL + " GROUP BY C.Uf,I.Cfop,I.Icms"
        Set TblConsImp = AbreTabela.SqlSELECT(SQL)
        
        SQL = "UPDATE T" + UsuarioCodigo + "_LivSaldoApuCfopRel SET " + Chr(13)
        SQL = SQL + " ICMSST = 0, IPI = 0"
        AbreTabela.SqlSELECT (SQL)
            
        SQL = "UPDATE T" + UsuarioCodigo + "_LivSaldoApuCfopUfRel SET " + Chr(13)
        SQL = SQL + " ICMSST = 0, IPI = 0"
        AbreTabela.SqlSELECT (SQL)
        
        SQL = "UPDATE T" + UsuarioCodigo + "_LivSaldoApuAlUfRel SET " + Chr(13)
        SQL = SQL + " ICMSST = 0, IPI = 0"
        AbreTabela.SqlSELECT (SQL)
        
        If Not (TblConsImp.EOF) Then
           TblConsImp.MoveFirst
           While Not (TblConsImp.EOF)
          
            
            SQL = "UPDATE T" + UsuarioCodigo + "_LivSaldoApuCfopRel SET " + Chr(13)
            SQL = SQL + " ICMSST = Nvl(ICMSST,0) + " + MSqlNum(TblConsImp("ValorSt")) + "," + Chr(13)
            SQL = SQL + " IPI = Nvl(IPI,0) + " + MSqlNum(TblConsImp("IPI")) + Chr(13)
            SQL = SQL + " WHERE CFOP = " + MSqlStr(TblConsImp("CFOP"))
            AbreTabela.SqlSELECT (SQL)
            
            SQL = "UPDATE T" + UsuarioCodigo + "_LivSaldoApuCfopUfRel SET " + Chr(13)
            SQL = SQL + " ICMSST = Nvl(ICMSST,0) + " + MSqlNum(TblConsImp("ValorSt")) + "," + Chr(13)
            SQL = SQL + " IPI = Nvl(IPI,0) + " + MSqlNum(TblConsImp("IPI")) + Chr(13)
            SQL = SQL + " WHERE CFOP = " + MSqlStr(TblConsImp("CFOP")) + Chr(13)
            SQL = SQL + " AND UF = " + MSqlStr(TblConsImp("UF"))
            AbreTabela.SqlSELECT (SQL)
            
            SQL = "UPDATE T" + UsuarioCodigo + "_LivSaldoApuAlUfRel SET " + Chr(13)
            SQL = SQL + " ICMSST = Nvl(ICMSST,0) + " + MSqlNum(TblConsImp("ValorSt")) + "," + Chr(13)
            SQL = SQL + " IPI = Nvl(IPI,0) + " + MSqlNum(TblConsImp("IPI")) + Chr(13)
            SQL = SQL + " WHERE UF = " + MSqlStr(TblConsImp("UF"))
            AbreTabela.SqlSELECT (SQL)
            
            TblConsImp.MoveNext
           Wend
        End If
         Set TblConsImp = Nothing
        
            SQL = "UPDATE T" + UsuarioCodigo + "_LivSaldoApuCfopRel SET " + Chr(13)
            SQL = SQL + " OUTRASSAI = OUTRASSAI - ICMSST - IPI"
            AbreTabela.SqlSELECT (SQL)
            
            SQL = "UPDATE T" + UsuarioCodigo + "_LivSaldoApuCfopUfRel SET " + Chr(13)
            SQL = SQL + " OUTRASSAI = OUTRASSAI - ICMSST - IPI"
            AbreTabela.SqlSELECT (SQL)
            
            SQL = "UPDATE T" + UsuarioCodigo + "_LivSaldoApuAlUfRel SET " + Chr(13)
            SQL = SQL + " OUTRASSAI = OUTRASSAI - ICMSST - IPI"
            AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = "DROP TABLE  T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA    VARCHAR2(2),"
    SQL = SQL + " PERIODO    VARCHAR2(1024),"
    SQL = SQL + " UltPagina  NUMBER(5))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " (EMPRESA,PERIODO,UltPagina)"
    SQL = SQL + " VALUES ("
    SQL = SQL + MSqlStr(Empresa) + ","
    SQL = SQL + MSqlStr(Periodo) + ","
    SQL = SQL + MSqlStr(Val(TxtUltPagina) - 1) + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    TxtDatMin = DatMin
    TxtDatMax = DatMax
    '****************************************************************************************************************************
    Set FormName = Me
    '****************************************************************************************************************************
    Difal
    '****************************************************************************************************************************
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    
        Rpt = "LivApu5.rpt"
        '****************************************************************************************************************************
        Imprimir.ReportFileName = CaminhoRelatorio + Rpt
        '****************************************************************************************************************************
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        '****************************************************************************************************************************
        If UCase(Rpt) = UCase("LivApu5.rpt") Then Sql_LivApu5
        '****************************************************************************************************************************
        Imprimir.SQLQuery = SQL
        '****************************************************************************************************************************
        Imprimir.Action = 1
            '****************************************************************************************************************************
        If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        '****************************************************************************************************************************
        Imprimir.WindowTitle = Me.Caption
        '****************************************************************************************************************************
        Rpt = "LivApu5S.rpt"
        '****************************************************************************************************************************
        Imprimir.ReportFileName = CaminhoRelatorio + Rpt
        '****************************************************************************************************************************
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        '****************************************************************************************************************************
        If UCase(Rpt) = UCase("LivApu5S.rpt") Then Sql_LivApu5S
        '****************************************************************************************************************************
        Imprimir.SQLQuery = SQL
        '****************************************************************************************************************************
        Imprimir.Action = 1
        
        
    If UsuarioBanco <> "PG" Then
       
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        '****************************************************************************************************************************
        Imprimir.WindowTitle = Me.Caption
        '****************************************************************************************************************************
        Rpt = "LivApu1.rpt"
        '****************************************************************************************************************************
        Imprimir.ReportFileName = CaminhoRelatorio + Rpt
        '****************************************************************************************************************************
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        '****************************************************************************************************************************
        If UCase(Rpt) = UCase("LivApu1.rpt") Then Sql_LivApu1
        '****************************************************************************************************************************
        Imprimir.SQLQuery = SQL
         '****************************************************************************************************************************
        If UCase(Rpt) = UCase("LivApu1.rpt") Then
            '*************************************************************************************************************************
            RptSub = "LivApu1Entrada.rpt"
            Imprimir.SubreportToChange = RptSub
            If UCase(RptSub) = UCase("LivApu1Entrada.rpt") Then Sql_LivApu1_LivApu1Entrada
            Imprimir.SQLQuery = SQL
            Imprimir.SubreportToChange = ""
            '*************************************************************************************************************************
            RptSub = "LivApu1A.rpt"
            Imprimir.SubreportToChange = RptSub
            If UCase(RptSub) = UCase("LivApu1A.rpt") Then Sql_LivApu1_LivApu1A
            Imprimir.SQLQuery = SQL
            Imprimir.SubreportToChange = ""
            '*************************************************************************************************************************
            RptSub = "LivApu2Entrada.rpt"
            Imprimir.SubreportToChange = RptSub
            If UCase(RptSub) = UCase("LivApu2Entrada.rpt") Then Sql_LivApu1_LivApu2Entrada
            Imprimir.SQLQuery = SQL
            Imprimir.SubreportToChange = ""
            '*************************************************************************************************************************
            RptSub = "LivApu2A.rpt"
            Imprimir.SubreportToChange = RptSub
            If UCase(RptSub) = UCase("LivApu2A.rpt") Then Sql_LivApu1_LivApu2A
            Imprimir.SQLQuery = SQL
            Imprimir.SubreportToChange = ""
            '*************************************************************************************************************************
            RptSub = "LivApu1Entrada01.rpt"
            Imprimir.SubreportToChange = RptSub
            If UCase(RptSub) = UCase("LivApu1Entrada01.rpt") Then Sql_LivApu1_LivApu1Entrada01
            Imprimir.SQLQuery = SQL
            Imprimir.SubreportToChange = ""
            '*************************************************************************************************************************
            RptSub = "LivApu1A01.rpt"
            Imprimir.SubreportToChange = RptSub
            If UCase(RptSub) = UCase("LivApu1A01.rpt") Then Sql_LivApu1_LivApu1A01
            Imprimir.SQLQuery = SQL
            Imprimir.SubreportToChange = ""
            '*************************************************************************************************************************
            Imprimir.Action = 1
            '*************************************************************************************************************************
        End If
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        SQL = " SELECT COUNT(*) FROM LivCodApuracaoVr" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) = 0 Then
           Set TblCons = Nothing
           GoTo 1000
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
        SQL = " DROP TABLE T" + UsuarioCodigo + "_LivCodApuracaoVrRel"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " CREATE TABLE T" + UsuarioCodigo + "_LivCodApuracaoVrRel AS " + Chr(13)
        SQL = SQL + " SELECT * FROM LivCodApuracaoVr" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        '****************************************************************************************************************************
        Rpt = "LivCodApuracaoVr.rpt"
        '****************************************************************************************************************************
        Imprimir.ReportFileName = CaminhoRelatorio + Rpt
        '****************************************************************************************************************************
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        '****************************************************************************************************************************
        If UCase(Rpt) = UCase("LivCodApuracaoVr.rpt") Then Sql_LivCodApuracaoVr
        '****************************************************************************************************************************
        Imprimir.SQLQuery = SQL
        '****************************************************************************************************************************
        Imprimir.Action = 1
        '****************************************************************************************************************************
1000
        DoEvents
        '****************************************************************************************************************************
         Me.Caption = "Gerando Relatorio ..."
        '****************************************************************************************************************************
        SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
        AbreTabela.SqlSELECT (SQL)
        '*****************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs AS" + Chr(13)
        SQL = SQL + "  SELECT Codigo AS Empresa ," + Chr(13)
        SQL = SQL + MSqlStr("PERÍODO : " + DatMin + " A " + DatMax) + " AS Periodo" + Chr(13)
        SQL = SQL + " FROM CadEmpresa" + Chr(13)
        SQL = SQL + " WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*****************************************************************************************************************************
        SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivApuracaoTmp"
        AbreTabela.SqlSELECT (SQL)
        '*****************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivApuracaoTmp" + Chr(13)
        SQL = SQL + " ("
        SQL = SQL + " Empresa          VARCHAR2(2) ," + Chr(13)
        SQL = SQL + " DentroFora       VARCHAR2(1) ," + Chr(13)
        SQL = SQL + " Aliquota         NUMBER(10,3)," + Chr(13)
        SQL = SQL + " BaseCalculoEnt   NUMBER(16,4)," + Chr(13)
        SQL = SQL + " ValorIcmsEnt     NUMBER(16,4)," + Chr(13)
        SQL = SQL + " BaseCalculoSai   NUMBER(16,4)," + Chr(13)
        SQL = SQL + " ValorIcmsSai     NUMBER(16,4) " + Chr(13)
        SQL = SQL + " )"
        AbreTabela.SqlSELECT (SQL)
        '*****************************************************************************************************************************
        SQL = " CREATE INDEX IX_LivApuracaoTmp_Emp  ON " + "T" + UsuarioCodigo + "_LivApuracaoTmp (Empresa) COMPUTE STATISTICS NOLOGGING"
        AbreTabela.SqlSELECT (SQL)
        '*****************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivApuracaoTmp" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " G.Empresa                  AS Empresa       ," + Chr(13)
        SQL = SQL + " DECODE(SUBSTR(G.Cfop,1,1),'1','D','F')   AS DentroFora       ," + Chr(13)
        SQL = SQL + " CASE WHEN NVL(I.Fecp,0) = 0 THEN I.Icms ELSE I.Icms + 2 END  AS Aliquota      ," + Chr(13)
        SQL = SQL + " SUM(I.BaseIcms)                          AS BaseIcmsEnt   ," + Chr(13)
        SQL = SQL + " SUM(I.ValorIcms+NVL(I.Fecp,0))           AS ValorIcmsEnt  ," + Chr(13)
        SQL = SQL + " 0                          AS ValorIcmsSai  ," + Chr(13)
        SQL = SQL + " 0                          AS ValorIcmsSai   " + Chr(13)
        SQL = SQL + " FROM   EstGems         G," + Chr(13)
        SQL = SQL + "        EstGemsItem     I " + Chr(13)
        SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   G.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(DatMin) + " AND   " + MSqlDat(DatMax) + Chr(13)
        SQL = SQL + " AND   G.TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + " AND   G.RegFiscal IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   G.ConferidoOk IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   G.Documento IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   G.DocumentoEspecie NOT IN ('CE','CT')" + Chr(13)
        SQL = SQL + " AND   G.Situacaodocfiscal NOT IN ('02', '04', '05')" + Chr(13)
        SQL = SQL + " AND   G.DocumentoEspecie IN (SELECT Codigo FROM CobDocTipo WHERE Fiscal IS NOT NULL)" + Chr(13)
        SQL = SQL + " AND   G.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms IS NOT NULL)" + Chr(13)
        SQL = SQL + " AND   G.ChaveNfe IS NOT NULL " + Chr(13)
        SQL = SQL + " GROUP BY " + Chr(13)
        SQL = SQL + " G.Empresa         ," + Chr(13)
        SQL = SQL + " DECODE(SUBSTR(G.Cfop,1,1),'1','D','F') ," + Chr(13)
        SQL = SQL + " CASE WHEN NVL(I.Fecp,0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*****************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivApuracaoTmp" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " V.Empresa                  AS Empresa       ," + Chr(13)
        SQL = SQL + " DECODE(SUBSTR(V.Cfop,1,1),'5','D','F')   AS DentroFora       ," + Chr(13)
        SQL = SQL + " CASE WHEN NVL(I.Fecp,0) = 0 THEN I.Icms ELSE I.Icms + 2 END  AS Aliquota      ," + Chr(13)
        SQL = SQL + " 0                          AS BaseIcmsEnt   ," + Chr(13)
        SQL = SQL + " 0                          AS ValorIcmsEnt  ," + Chr(13)
        SQL = SQL + " SUM(I.BaseIcms)                          AS BaseIcmsSai   ," + Chr(13)
        SQL = SQL + " SUM(I.ValorIcms+NVL(I.Fecp,0))           AS ValorIcmsSai   " + Chr(13)
        SQL = SQL + " FROM   VendaPedido     V," + Chr(13)
        SQL = SQL + "        VendaPedidoItem I " + Chr(13)
        SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   V.DataPedido BETWEEN " + MSqlDat(DatMin) + " AND   " + MSqlDat(DatMax) + Chr(13)
        SQL = SQL + " AND   V.EntSai IN ('S')" + Chr(13)
        SQL = SQL + " AND   V.Nota IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   V.CanceladoOk IS NULL" + Chr(13)
        SQL = SQL + " AND   SUBSTR(V.Cfop,2,3) <> '929'" + Chr(13)
        SQL = SQL + " AND   V.Situacaodocfiscal NOT IN ('02', '04', '05')" + Chr(13)
        SQL = SQL + " AND   V.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms IS NOT NULL)" + Chr(13)
        SQL = SQL + " GROUP BY " + Chr(13)
        SQL = SQL + " V.Empresa         ," + Chr(13)
        SQL = SQL + " DECODE(SUBSTR(V.Cfop,1,1),'5','D','F') ," + Chr(13)
        SQL = SQL + " CASE WHEN NVL(I.Fecp,0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
        SQL = SQL + " UNION ALL          " + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " V.Empresa                  AS Empresa       ," + Chr(13)
        SQL = SQL + " DECODE(SUBSTR(I.Cfop,1,1),'5','D','F')   AS DentroFora       ," + Chr(13)
        SQL = SQL + "  CASE WHEN NVL(I.Valor_Fcp,0) = 0 THEN I.Aliquota ELSE I.Aliquota + 2 END  AS Aliquota      ," + Chr(13)
        SQL = SQL + " 0                          AS BaseIcmsEnt   ," + Chr(13)
        SQL = SQL + " 0                          AS ValorIcmsEnt  ," + Chr(13)
        SQL = SQL + " SUM(I.BaseIcms)            AS BaseIcmsSai   ," + Chr(13)
        SQL = SQL + " SUM(I.ValorIcms+NVL(I.Valor_Fcp,0))            AS ValorIcmsSai   " + Chr(13)
        SQL = SQL + " FROM   VendaEcf          V," + Chr(13)
        SQL = SQL + "        VendaEcfCupomItem I " + Chr(13)
        SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   V.Data BETWEEN " + MSqlDat(DatMin) + " AND   " + MSqlDat(DatMax) + Chr(13)
        SQL = SQL + " AND   I.Total > 0" + Chr(13)
        SQL = SQL + " GROUP BY " + Chr(13)
        SQL = SQL + " V.Empresa         ," + Chr(13)
        SQL = SQL + " DECODE(SUBSTR(I.Cfop,1,1),'5','D','F') ," + Chr(13)
        SQL = SQL + " CASE WHEN NVL(I.Valor_Fcp,0) = 0 THEN I.Aliquota ELSE I.Aliquota + 2 END" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*****************************************************************************************************************************
        SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivApuracaoRel"
        AbreTabela.SqlSELECT (SQL)
        '*****************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivApuracaoRel" + Chr(13)
        SQL = SQL + " ("
        SQL = SQL + " Empresa          VARCHAR2(2) ," + Chr(13)
        SQL = SQL + " DentroFora       VARCHAR2(1) ," + Chr(13)
        SQL = SQL + " Aliquota         NUMBER(10,3)," + Chr(13)
        SQL = SQL + " BaseCalculoEnt   NUMBER(16,4)," + Chr(13)
        SQL = SQL + " ValorIcmsEnt     NUMBER(16,4)," + Chr(13)
        SQL = SQL + " BaseCalculoSai   NUMBER(16,4)," + Chr(13)
        SQL = SQL + " ValorIcmsSai     NUMBER(16,4) " + Chr(13)
        SQL = SQL + " )"
        AbreTabela.SqlSELECT (SQL)
        '*****************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivApuracaoRel" + Chr(13)
        SQL = SQL + " SELECT"
        SQL = SQL + " Empresa                              ," + Chr(13)
        SQL = SQL + " DentroFora                           ," + Chr(13)
        SQL = SQL + " Aliquota                             ," + Chr(13)
        SQL = SQL + " SUM(BaseCalculoEnt) AS BaseCalculoEnt," + Chr(13)
        SQL = SQL + " SUM(ValorIcmsEnt)   AS ValorIcmsEnt  ," + Chr(13)
        SQL = SQL + " SUM(BaseCalculoSai) AS BaseCalculoSai," + Chr(13)
        SQL = SQL + " SUM(ValorIcmsSai)   AS ValorIcmsSai   " + Chr(13)
        SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivApuracaoTmp" + Chr(13)
        SQL = SQL + " GROUP BY " + Chr(13)
        SQL = SQL + " Empresa         ," + Chr(13)
        SQL = SQL + " DentroFora      ," + Chr(13)
        SQL = SQL + " Aliquota         " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*****************************************************************************************************************************
        SQL = " DELETE " + "T" + UsuarioCodigo + "_LivApuracaoRel" + Chr(13)
        SQL = SQL + " WHERE BaseCalculoEnt = 0" + Chr(13)
        SQL = SQL + " AND   ValorIcmsEnt   = 0" + Chr(13)
        SQL = SQL + " AND   BaseCalculoSai = 0" + Chr(13)
        SQL = SQL + " AND   ValorIcmsSai   = 0" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*****************************************************************************************************************************
        Me.Caption = "Gerando Relatorio ..."
        '*****************************************************************************************************************************
        If UsuarioBanco <> "PG" Then
            If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
            '*****************************************************************************************************************************
            Imprimir.WindowTitle = Me.Caption
            '*****************************************************************************************************************************
            Rpt = "LivApuracaoRel1.rpt"
            '*****************************************************************************************************************************
            Imprimir.ReportFileName = CaminhoRelatorio + Rpt
            '*****************************************************************************************************************************
            If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
            '*****************************************************************************************************************************
            If UCase(Rpt) = UCase("LivApuracaoRel1.Rpt") Then Sql_LivApuracaoRel1
            '*****************************************************************************************************************************
            Imprimir.SQLQuery = SQL
            '*****************************************************************************************************************************
            Imprimir.Action = 1
            '*****************************************************************************************************************************
        End If
    End If
    Screen.MousePointer = 0
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivApuracaoRel1()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivApuracaoRel.DentroFora," + Chr(13)
    SQL = SQL + "     LivApuracaoRel.Aliquota," + Chr(13)
    SQL = SQL + "     LivApuracaoRel.BaseCalculoEnt," + Chr(13)
    SQL = SQL + "     LivApuracaoRel.ValorIcmsEnt," + Chr(13)
    SQL = SQL + "     LivApuracaoRel.BaseCalculoSai," + Chr(13)
    SQL = SQL + "     LivApuracaoRel.ValorIcmsSai," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivApuracaoRel LivApuracaoRel," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivApuracaoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivApuracaoRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   LivApuracaoRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
End Sub
Private Sub Sql_LivApu5()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.Empresa," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeOutDebitos1," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeOutDebitos2," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeOutDebitos3," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeOutDebitos4," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeOutDebitos5," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeEstCreditos1," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeEstCreditos2," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeEstCreditos3," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeEstCreditos4," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeEstCreditos5," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeOutCreditos1," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeOutCreditos2," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeOutCreditos3," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeOutCreditos4," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeOutCreditos5," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeEstDebitos1," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeEstDebitos2," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeEstDebitos3," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeEstDebitos4," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeEstDebitos5," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.OutrosDebitos1," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.OutrosDebitos2," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.OutrosDebitos3," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.OutrosDebitos4," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.OutrosDebitos5," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.OutrosDebitosTot," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.EstornoCreditos1," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.EstornoCreditos2," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.EstornoCreditos3," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.EstornoCreditos4," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.EstornoCreditos5," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.EstornoCreditoStOt," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.OutrosCreditos1," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.OutrosCreditos2," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.OutrosCreditos3," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.OutrosCreditos4," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.OutrosCreditos5," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.OutrosCreditoStOt," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.EstornoDebitos1," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.EstornoDebitos2," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.EstornoDebitos3," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.EstornoDebitos4," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.EstornoDebitos5," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.EstornoDebitosTot," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.ImpostosAiIcms," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.ImpostoEntIcms," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.SaldoCredorAnt," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.SaldoDevedor," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.SaldoCredor," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.ImpostoRecolher," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.DeducaoTot," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.ImpostoEntSimplesIcms," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.AjoutrosCreditos," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.AjoutrosCreditosPresumido," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeAjoutrosCreditos," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeAjoutrosCreditosPresumido," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.NomeImpostoEntSimplesIcms," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.FecpDebito," + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.FeCpCredito," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSaldoApuRel LivSaldoApuRel," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".CadEmpresa CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + "     LivSaldoApuRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   LivSaldoApuRel.Empresa = CadEmpresa.Codigo" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivApu5S()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     LivSaldoApuAliqRel.Empresa," + Chr(13)
    SQL = SQL + "     LivSaldoApuAliqRel.Uf," + Chr(13)
    SQL = SQL + "     LivSaldoApuAliqRel.Aliquota," + Chr(13)
    SQL = SQL + "     LivSaldoApuAliqRel.BaseCalculoEnt," + Chr(13)
    SQL = SQL + "     LivSaldoApuAliqRel.ImpostoEnt," + Chr(13)
    SQL = SQL + "     LivSaldoApuAliqRel.BaseCalculoSai," + Chr(13)
    SQL = SQL + "     LivSaldoApuAliqRel.ImpostosAi," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     Cep.Uf" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSaldoApuAliqRel LivSaldoApuAliqRel," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".Cep Cep" + Chr(13)
    SQL = SQL + " WHERE LivSaldoApuAliqRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivSaldoApuAliqRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivSaldoApuAliqRel.Empresa ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivApu1()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "         CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "         CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "         CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "         CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "         CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "         CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "         CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "         CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "         WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "         WorkEmpObs.UltPagina," + Chr(13)
    SQL = SQL + "         CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "         CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSaldoApuRel LivSaldoApuRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivSaldoApuRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivSaldoApuRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivApu1_LivApu1Entrada()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopRel.Cfop," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopRel.VrContabilEnt," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopRel.BaseCalculoEnt," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopRel.ImpostoEnt," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopRel.Isentasent," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopRel.OutrasEnt" + Chr(13)
    SQL = SQL + " FROM  " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSaldoApuCfopRel LivSaldoApuCfopRel" + Chr(13)
    SQL = SQL + " WHERE  (LivSaldoApuCfopRel.Cfop<'5000'" + Chr(13)
    SQL = SQL + "         OR" + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopRel.Cfop>'6999'" + Chr(13)
    SQL = SQL + "        )" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivApu1_LivApu1A()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopRel.Cfop," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopRel.VrContabilSai," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopRel.BaseCalculoSai," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopRel.ImpostosAi," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopRel.IsentasSai," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopRel.OutrasSai" + Chr(13)
    SQL = SQL + " FROM  " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSaldoApuCfopRel LivSaldoApuCfopRel" + Chr(13)
    SQL = SQL + " WHERE  (LivSaldoApuCfopRel.Cfop<'1000'" + Chr(13)
    SQL = SQL + "         OR" + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopRel.Cfop>'4999'" + Chr(13)
    SQL = SQL + "        )" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivApu1_LivApu2Entrada()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "         LivSaldoApuAlUfRel.Uf," + Chr(13)
    SQL = SQL + "         LivSaldoApuAlUfRel.VrContabilEnt," + Chr(13)
    SQL = SQL + "         LivSaldoApuAlUfRel.BaseCalculoEnt," + Chr(13)
    SQL = SQL + "         LivSaldoApuAlUfRel.ImpostoEnt," + Chr(13)
    SQL = SQL + "         LivSaldoApuAlUfRel.Isentasent," + Chr(13)
    SQL = SQL + "         LivSaldoApuAlUfRel.OutrasEnt" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSaldoApuAlUfRel LivSaldoApuAlUfRel" + Chr(13)
    SQL = SQL + " ORDER BY LivSaldoApuAlUfRel.Uf Asc" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivApu1_LivApu2A()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " LivSaldoApuAlUfRel.Uf," + Chr(13)
    SQL = SQL + " LivSaldoApuAlUfRel.VrContabilSai," + Chr(13)
    SQL = SQL + " LivSaldoApuAlUfRel.BaseCalculoSai," + Chr(13)
    SQL = SQL + " LivSaldoApuAlUfRel.ImpostosAi," + Chr(13)
    SQL = SQL + " LivSaldoApuAlUfRel.IsentasSai," + Chr(13)
    SQL = SQL + " LivSaldoApuAlUfRel.OutrasSai" + Chr(13)
    SQL = SQL + " FROM  " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSaldoApuAlUfRel LivSaldoApuAlUfRel" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivApu1_LivApu1Entrada01()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopUfRel.Cfop," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopUfRel.Uf," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopUfRel.VrContabilEnt," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopUfRel.BaseCalculoEnt," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopUfRel.ImpostoEnt," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopUfRel.Isentasent," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopUfRel.OutrasEnt" + Chr(13)
    SQL = SQL + " FROM  " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSaldoApuCfopUfRel LivSaldoApuCfopUfRel" + Chr(13)
    SQL = SQL + " WHERE  (LivSaldoApuCfopUfRel.Cfop<'5000'" + Chr(13)
    SQL = SQL + "         OR" + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopUfRel.Cfop>'6999'" + Chr(13)
    SQL = SQL + "        )" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivApu1_LivApu1A01()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopUfRel.Cfop," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopUfRel.Uf," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopUfRel.VrContabilSai," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopUfRel.BaseCalculoSai," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopUfRel.ImpostosAi," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopUfRel.IsentasSai," + Chr(13)
    SQL = SQL + "         LivSaldoApuCfopUfRel.OutrasSai" + Chr(13)
    SQL = SQL + " FROM  " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSaldoApuCfopUfRel LivSaldoApuCfopUfRel" + Chr(13)
    SQL = SQL + " WHERE (LivSaldoApuCfopUfRel.Cfop<'1000'" + Chr(13)
    SQL = SQL + "        OR" + Chr(13)
    SQL = SQL + "        LivSaldoApuCfopUfRel.Cfop>'4999'" + Chr(13)
    SQL = SQL + "       )" + Chr(13)
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub Acerta_LivSaldoApuRel()
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
        SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuRel ADD Deducaotot NUMERIC(18,4)"
    Else
        SQL = "ALTER TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuRel ADD (Deducaotot NUMBER(18,4))"
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "  SELECT DeducaoTot FROM LivSaldoApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    Set TblConsDeducaoTot = AbreTabela.SqlSELECT(SQL)
    DeducaoTot = TblConsDeducaoTot("DeducaoTot")
    Set TblConsDeducaoTot = Nothing
   '****************************************************************************************************************************
    SQL = " SELECT Empresa, " + Chr(13)
    SQL = SQL + " MesAno, " + Chr(13)
    SQL = SQL + " OutrosDebitosTot + EstornoCreditosTot + ImpostoSaiicms + ValorIcmsDifal AS TotalDebito, " + Chr(13)
    SQL = SQL + " OutrosCreditosTot + EstornoDebitosTot + ImpostoEnticms + ImpostoEntSimplesIcms + AjOutrosCreditos AS TotalCredito, " + Chr(13)
    SQL = SQL + " OutrosCreditosTot + EstornoDebitosTot + ImpostoEnticms + ImpostoEntSimplesIcms + AjOutrosCreditos + SaldoCredorAnt AS TotalGeralCredito, " + Chr(13)
    SQL = SQL + " (OutrosDebitosTot + EstornoCreditosTot + ImpostoSaiicms + ValorIcmsDifal) - (OutrosCreditosTot + EstornoDebitosTot + ImpostoEnticms + AjOutrosCreditos + SaldoCredorAnt) AS SaldoDevedor " + Chr(13)
    SQL = SQL + " FROM T" + UsuarioCodigo + "_LivSaldoApuRel " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '******************************************************************************************************************************
    SQL = " UPDATE T" + UsuarioCodigo + "_LivSaldoApuRel " + Chr(13)
    SQL = SQL + " SET TotalDebito = " + MSqlNum(TblCons("TotalDebito")) + Chr(13)
    SQL = SQL + ", DeducaoTot = " + MSqlNum(DeducaoTot) + Chr(13)
    SQL = SQL + ", TotalCredito = " + MSqlNum(TblCons("TotalCredito")) + Chr(13)
    SQL = SQL + ", TotalGeralCredito = " + MSqlNum(TblCons("TotalGeralCredito")) + Chr(13)
    If TblCons("SaldoDevedor") >= 0 Then
       SQL = SQL + ", SaldoDevedor = " + MSqlNum(TblCons("SaldoDevedor")) + Chr(13)
    Else
       SQL = SQL + ", SaldoDevedor = 0" + Chr(13)
    End If
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    Set TblCons = Nothing
End Sub
Private Sub Difal()
    '******************************************************************************************************************************
    '******************************** DIFAL ***************************************************************************************
    '******************************************************************************************************************************
    SQL = "SELECT SUM(ValorIcmsDifal) AS ValorIcmsDifal FROM EstGemsItem " + Chr(13)
    SQL = SQL + " WHERE Registro IN (SELECT Registro FROM  EstGems" + Chr(13)
    SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                    AND   Data BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + "                    )" + Chr(13)
    SQL = SQL + " AND   Cfop = '2551'" + Chr(13)
    Set TblConsDifal = AbreTabela.SqlSELECT(SQL)
    DebAtvPermanante = MVal(TblConsDifal("ValorIcmsDifal"))
    Set TblConsDifal = Nothing
    '************************************************************************************************************
    SQL = "SELECT SUM(ValorIcmsDifal) AS ValorIcmsDifal FROM EstGemsItem " + Chr(13)
    SQL = SQL + " WHERE Registro IN (SELECT Registro FROM  EstGems" + Chr(13)
    SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                    AND   Data BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + "                    )" + Chr(13)
    SQL = SQL + " AND   Cfop = '2556'" + Chr(13)
    Set TblConsDifal = AbreTabela.SqlSELECT(SQL)
    DebUsoConsumo = MVal(TblConsDifal("ValorIcmsDifal"))
    Set TblConsDifal = Nothing
    '************************************************************************************************************
    If DebAtvPermanante <> 0 Then
        SQL = " UPDATE T" + UsuarioCodigo + "_LivSaldoApuRel SET" + Chr(13)
        SQL = SQL + " NomeOutDebitos4 = 'DEBITO DE DIFERENCIAL DE ALIQUOTA DE ATIVO PERMANENTE'," + Chr(13)
        SQL = SQL + " OutrosDebitos4 = " + MSqlNum(DebAtvPermanante) + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '******************************************************************************************************************************
    If DebUsoConsumo <> 0 Then
        SQL = " UPDATE T" + UsuarioCodigo + "_LivSaldoApuRel SET" + Chr(13)
        SQL = SQL + " NomeOutDebitos5 = 'DEBITO DE DIFERENCIAL DE MATERIAL DE USO E CONSUMO'," + Chr(13)
        SQL = SQL + " OutrosDebitos5 = " + MSqlNum(DebUsoConsumo) + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '******************************************************************************************************************************
    SQL = " UPDATE T" + UsuarioCodigo + "_LivSaldoApuRel SET" + Chr(13)
    SQL = SQL + " OutrosDebitosTot = OutrosDebitosTot + " + MSqlNum(DebAtvPermanante + DebUsoConsumo) + " " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************
   'SQL = " UPDATE T" + UsuarioCodigo + "_LivSaldoApuRel SET" + Chr(13)
   'SQL = SQL + " SaldoDevedor = SaldoDevedor + " + MSqlNum(DebAtvPermanante + DebUsoConsumo) + " " + Chr(13)
   'SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
   'SQL = SQL + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
   'AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************
End Sub
Private Sub Centralizacao()
    '******************************************************************************************************************************
    SQL = "DELETE LivCodApuracaoVrTmp " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************
    SQL = "DELETE LivCodApuracaoVr " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Transferencia = 'X'" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************
    SQL = "DELETE LivCodApuracaoTransGia " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************
    SQL = "INSERT INTO LivCodApuracaoVrTmp" + Chr(13)
    SQL = SQL + " SELECT * FROM LivCodApuracaoVr" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Transferencia IS NULL" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************
    SQL = " SELECT Ped.Empresa," + Chr(13)
    SQL = SQL + "  Ped.Cfop," + Chr(13)
    SQL = SQL + "  Ped.Nota," + Chr(13)
    SQL = SQL + "  Ped.DataPedido AS Data," + Chr(13)
    SQL = SQL + "  Ped.TransfSaldoIcms," + Chr(13)
    SQL = SQL + "  TO_NUMBER(Replace(Cod.Codigo, '-', '')) AS EmpRecebe," + Chr(13)
    SQL = SQL + "  Cod.Codigo AS Centralizadora, " + Chr(13)
    SQL = SQL + "  Des.IeRg AS Inscricao, " + Chr(13)
    SQL = SQL + "  Cep.UF" + Chr(13)
    SQL = SQL + " FROM VendaPedido Ped," + Chr(13)
    SQL = SQL + "      CodPessoas  Cod," + Chr(13)
    SQL = SQL + "      CadDestinatario Des," + Chr(13)
    SQL = SQL + "      CadEmpresa   Cad," + Chr(13)
    SQL = SQL + "      Cep Cep" + Chr(13)
    SQL = SQL + " WHERE Ped.DataPedido BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Ped.Empresa") + Chr(13)
    SQL = SQL + "   AND Cep.Codigo = Cad.Cep" + Chr(13)
    SQL = SQL + "   AND Des.Codigo = Cod.Codigo" + Chr(13)
    SQL = SQL + "   AND Ped.Empresa = Cad.Codigo" + Chr(13)
    SQL = SQL + "   AND Ped.Destinatario = Cod.Codigo" + Chr(13)
    SQL = SQL + "   AND Ped.SituacaoDocFiscal = '08'" + Chr(13)
    SQL = SQL + "   AND Ped.TipoMovimento IN (SELECT Codigo FROM CadTipomovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + "   AND SUBSTR(Ped.Cfop, 2, 3) IN ('605', '602')" + Chr(13)
    SQL = SQL + " GROUP BY Ped.Empresa," + Chr(13)
    SQL = SQL + "          Ped.Cfop," + Chr(13)
    SQL = SQL + "          Ped.Nota," + Chr(13)
    SQL = SQL + "          Ped.DataPedido," + Chr(13)
    SQL = SQL + "          Ped.TransfSaldoIcms," + Chr(13)
    SQL = SQL + "          Cod.Codigo," + Chr(13)
    SQL = SQL + "          Des.IeRg," + Chr(13)
    SQL = SQL + "          Cep.UF" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '***************************************************************************************************************************
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            If (Right(TblCons("Cfop"), 3) = "605" And TblCons("TransfSaldoIcms") > 0) Then
                '*******************************************************************************************************************
                SQL = "SELECT NVL(MAX(Sequencia),0) + 1 AS Sequencia FROM LivCodApuracaoVrTmp"
                Set TblConsSeq = AbreTabela.SqlSELECT(SQL)
                '*******************************************************************************************************************
                'UF029999
                'nesta condição gera um credito para anular o debito da loja
                SQL = "INSERT INTO LivCodApuracaoVrTmp (" + Chr(13)
                SQL = SQL + "Empresa" + ", " + Chr(13)
                SQL = SQL + "MesAno" + ", " + Chr(13)
                SQL = SQL + "Sequencia" + ", " + Chr(13)
                SQL = SQL + "Codigo" + ", " + Chr(13)
                SQL = SQL + "Tipo" + ", " + Chr(13)
                SQL = SQL + "Valor" + ", " + Chr(13)
                SQL = SQL + "Observacao" + ", " + Chr(13)
                SQL = SQL + "Transferencia" + ") " + Chr(13)
                SQL = SQL + "VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblCons("Empresa")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(Format(TblCons("Data"), "MMYY")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(PFormat(TblConsSeq("Sequencia"), "####")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(Trim(TblCons("UF")) + "029999") + ", " + Chr(13)
                SQL = SQL + MSqlStr(3) + ", " + Chr(13)
                SQL = SQL + MSqlNum(TblCons("TransfSaldoIcms")) + ", " + Chr(13)
                SQL = SQL + MSqlStr("TRANSFERENCIA DE SALDO DEVEDOR DA EMPRESA " + TblCons("Empresa") + " PARA A " + PFormat(TblCons("EmpRecebe"), "##") + ", NOTA " + TblCons("Nota") + ", VALOR " + Trim(PFormat(TblCons("TransfSaldoIcms"), "999999#,##"))) + ", " + Chr(13)
                SQL = SQL + MSqlStr("X") + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '*******************************************************************************************************************
                '007.29
                SQL = " INSERT INTO LivCodApuracaoTransGia (" + Chr(13)
                SQL = SQL + "Empresa" + ", " + Chr(13)
                SQL = SQL + "MesAno" + ", " + Chr(13)
                SQL = SQL + "DataNota" + ", " + Chr(13)
                SQL = SQL + "ValTrans" + ", " + Chr(13)
                SQL = SQL + "Descricao" + ", " + Chr(13)
                SQL = SQL + "CodSubItem" + ", " + Chr(13)
                SQL = SQL + "IE" + ") " + Chr(13)
                SQL = SQL + "VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblCons("Empresa")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(Format(TblCons("Data"), "MMYY")) + ", " + Chr(13)
                SQL = SQL + MSqlDat(TblCons("Data")) + ", " + Chr(13)
                SQL = SQL + MSqlNum(TblCons("TransfSaldoIcms")) + ", " + Chr(13)
                SQL = SQL + MSqlStr("LANCAMENTO DE CREDITO, TRANSFERENCIA DE DEBITO DE ICMS") + ", " + Chr(13)
                SQL = SQL + MSqlStr("007.29") + ", " + Chr(13)
                SQL = SQL + MSqlStr(TblCons("Inscricao")) + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
            If (Right(TblCons("Cfop"), 3) = "602" And TblCons("TransfSaldoIcms") > 0) Then
                '*******************************************************************************************************************
                SQL = "SELECT NVL(MAX(Sequencia),0) + 1 AS Sequencia FROM LivCodApuracaoVrTmp"
                Set TblConsSeq = AbreTabela.SqlSELECT(SQL)
                '*******************************************************************************************************************
                'UF009999
                'nesta condição gera um debito para anular o credito da loja
                SQL = "INSERT INTO LivCodApuracaoVrTmp (" + Chr(13)
                SQL = SQL + "Empresa" + ", " + Chr(13)
                SQL = SQL + "MesAno" + ", " + Chr(13)
                SQL = SQL + "Sequencia" + ", " + Chr(13)
                SQL = SQL + "Codigo" + ", " + Chr(13)
                SQL = SQL + "Tipo" + ", " + Chr(13)
                SQL = SQL + "Valor" + ", " + Chr(13)
                SQL = SQL + "Observacao" + ", " + Chr(13)
                SQL = SQL + "Transferencia" + ") " + Chr(13)
                SQL = SQL + "VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblCons("Empresa")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(Format(TblCons("Data"), "MMYY")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(PFormat(TblConsSeq("Sequencia"), "####")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(Trim(TblCons("UF")) + "009999") + ", " + Chr(13)
                SQL = SQL + MSqlStr(1) + ", " + Chr(13)
                SQL = SQL + MSqlNum(TblCons("TransfSaldoIcms")) + ", " + Chr(13)
                SQL = SQL + MSqlStr("TRANSFERENCIA DE SALDO CREDOR DA EMPRESA " + TblCons("Empresa") + " PARA A " + PFormat(TblCons("EmpRecebe"), "##") + ", NOTA " + TblCons("Nota") + ", VALOR " + Trim(PFormat(TblCons("TransfSaldoIcms"), "999999#,##"))) + ", " + Chr(13)
                SQL = SQL + MSqlStr("X") + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '*******************************************************************************************************************
                '002.18
                SQL = " INSERT INTO LivCodApuracaoTransGia (" + Chr(13)
                SQL = SQL + "Empresa" + ", " + Chr(13)
                SQL = SQL + "MesAno" + ", " + Chr(13)
                SQL = SQL + "DataNota" + ", " + Chr(13)
                SQL = SQL + "ValTrans" + ", " + Chr(13)
                SQL = SQL + "Descricao" + ", " + Chr(13)
                SQL = SQL + "CodSubItem" + ", " + Chr(13)
                SQL = SQL + "IE" + ") " + Chr(13)
                SQL = SQL + "VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblCons("Empresa")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(Format(TblCons("Data"), "MMYY")) + ", " + Chr(13)
                SQL = SQL + MSqlDat(TblCons("Data")) + ", " + Chr(13)
                SQL = SQL + MSqlNum(TblCons("TransfSaldoIcms")) + ", " + Chr(13)
                SQL = SQL + MSqlStr("LANCAMENTO DE DEBITO, TRANSFERENCIA DE CREDITO DE ICMS") + ", " + Chr(13)
                SQL = SQL + MSqlStr("002.18") + ", " + Chr(13)
                SQL = SQL + MSqlStr(TblCons("Inscricao")) + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
            TblCons.MoveNext
        Wend
    '***************************************************************************************************************************
    End If
    '******************************************************************************************************************************
    SQL = " SELECT Est.Empresa," + Chr(13)
    SQL = SQL + "  Est.Cfop," + Chr(13)
    SQL = SQL + "  Est.Documento," + Chr(13)
    SQL = SQL + "  Est.Data," + Chr(13)
    SQL = SQL + "  Est.TransfSaldoIcms," + Chr(13)
    SQL = SQL + "  TO_NUMBER(Replace(Cod.Codigo, '-', '')) AS EmpEnvia," + Chr(13)
    SQL = SQL + "  Cod.Codigo AS Centralizada, " + Chr(13)
    SQL = SQL + "  Forn.IeRg AS Inscricao, " + Chr(13)
    SQL = SQL + "  Cep.UF" + Chr(13)
    SQL = SQL + " FROM EstGems    Est," + Chr(13)
    SQL = SQL + "      CodPessoas Cod," + Chr(13)
    SQL = SQL + "      CadFornecedor Forn," + Chr(13)
    SQL = SQL + "      CadEmpresa Cad," + Chr(13)
    SQL = SQL + "      Cep Cep" + Chr(13)
    SQL = SQL + " WHERE Est.Data BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + "   AND Est.DocumentoEmitente = Cod.Codigo" + Chr(13)
    SQL = SQL + "   AND Est.Empresa = Cad.Codigo" + Chr(13)
    SQL = SQL + "   AND Forn.Codigo = Cod.Codigo" + Chr(13)
    SQL = SQL + "   AND Cad.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + "   AND Est.SituacaoDocFiscal = '08'" + Chr(13)
    SQL = SQL + "   AND Est.TipoMovimento IN" + Chr(13)
    SQL = SQL + "           (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Est.Empresa") + Chr(13)
    SQL = SQL + "   AND SUBSTR(Est.Cfop, 2, 3) IN ('605', '602')" + Chr(13)
    SQL = SQL + " group by Est.Empresa," + Chr(13)
    SQL = SQL + "          Est.Cfop," + Chr(13)
    SQL = SQL + "          Est.Documento," + Chr(13)
    SQL = SQL + "          Est.Data," + Chr(13)
    SQL = SQL + "          Est.TransfSaldoIcms," + Chr(13)
    SQL = SQL + "          Cod.Codigo," + Chr(13)
    SQL = SQL + "          Forn.IeRg," + Chr(13)
    SQL = SQL + "          Cep.UF" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '***************************************************************************************************************************
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            If (Right(TblCons("Cfop"), 3) = "605" And TblCons("TransfSaldoIcms") > 0) Then
                '*******************************************************************************************************************
                SQL = "SELECT NVL(MAX(Sequencia),0) + 1 AS Sequencia FROM LivCodApuracaoVrTmp"
                Set TblConsSeq = AbreTabela.SqlSELECT(SQL)
                '*******************************************************************************************************************
                'UF009999
                'nesta condição gera um debito de recebimento das demais empresas
                SQL = "INSERT INTO LivCodApuracaoVrTmp (" + Chr(13)
                SQL = SQL + "Empresa" + ", " + Chr(13)
                SQL = SQL + "MesAno" + ", " + Chr(13)
                SQL = SQL + "Sequencia" + ", " + Chr(13)
                SQL = SQL + "Codigo" + ", " + Chr(13)
                SQL = SQL + "Tipo" + ", " + Chr(13)
                SQL = SQL + "Valor" + ", " + Chr(13)
                SQL = SQL + "Observacao" + ", " + Chr(13)
                SQL = SQL + "Transferencia" + ") " + Chr(13)
                SQL = SQL + "VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblCons("Empresa")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(Format(TblCons("Data"), "MMYY")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(PFormat(TblConsSeq("Sequencia"), "####")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(Trim(TblCons("UF")) + "009999") + ", " + Chr(13)
                SQL = SQL + MSqlStr(1) + ", " + Chr(13)
                SQL = SQL + MSqlNum(TblCons("TransfSaldoIcms")) + ", " + Chr(13)
                SQL = SQL + MSqlStr("RECEBIMENTO DE TRANSFERENCIA DE SALDO DEVEDOR DA EMPRESA " + PFormat(TblCons("EmpEnvia"), "##") + " PARA A " + PFormat(TblCons("Empresa"), "##") + ", NOTA " + TblCons("Documento") + ", VALOR " + Trim(PFormat(TblCons("TransfSaldoIcms"), "999999#,##"))) + ", " + Chr(13)
                SQL = SQL + MSqlStr("X") + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '*******************************************************************************************************************
                '002.19
                SQL = " INSERT INTO LivCodApuracaoTransGia (" + Chr(13)
                SQL = SQL + "Empresa" + ", " + Chr(13)
                SQL = SQL + "MesAno" + ", " + Chr(13)
                SQL = SQL + "DataNota" + ", " + Chr(13)
                SQL = SQL + "ValTrans" + ", " + Chr(13)
                SQL = SQL + "Descricao" + ", " + Chr(13)
                SQL = SQL + "CodSubItem" + ", " + Chr(13)
                SQL = SQL + "IE" + ") " + Chr(13)
                SQL = SQL + "VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblCons("Empresa")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(Format(TblCons("Data"), "MMYY")) + ", " + Chr(13)
                SQL = SQL + MSqlDat(TblCons("Data")) + ", " + Chr(13)
                SQL = SQL + MSqlNum(TblCons("TransfSaldoIcms")) + ", " + Chr(13)
                SQL = SQL + MSqlStr("LANCAMENTO DE DEBITO, TRANSFERENCIA DE DEBITO DE ICMS") + ", " + Chr(13)
                SQL = SQL + MSqlStr("002.19") + ", " + Chr(13)
                SQL = SQL + MSqlStr(TblCons("Inscricao")) + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
            If (Right(TblCons("Cfop"), 3) = "602" And TblCons("TransfSaldoIcms") > 0) Then
                '*******************************************************************************************************************
                SQL = "SELECT NVL(MAX(Sequencia),0) + 1 AS Sequencia FROM LivCodApuracaoVrTmp"
                Set TblConsSeq = AbreTabela.SqlSELECT(SQL)
                '*******************************************************************************************************************
                'UF029999
                'nesta condição gera um credito de recebimento das demais empresas
                SQL = "INSERT INTO LivCodApuracaoVrTmp (" + Chr(13)
                SQL = SQL + "Empresa" + ", " + Chr(13)
                SQL = SQL + "MesAno" + ", " + Chr(13)
                SQL = SQL + "Sequencia" + ", " + Chr(13)
                SQL = SQL + "Codigo" + ", " + Chr(13)
                SQL = SQL + "Tipo" + ", " + Chr(13)
                SQL = SQL + "Valor" + ", " + Chr(13)
                SQL = SQL + "Observacao" + ", " + Chr(13)
                SQL = SQL + "Transferencia" + ") " + Chr(13)
                SQL = SQL + "VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblCons("Empresa")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(Format(TblCons("Data"), "MMYY")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(PFormat(TblConsSeq("Sequencia"), "####")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(Trim(TblCons("UF")) + "029999") + ", " + Chr(13)
                SQL = SQL + MSqlStr(3) + ", " + Chr(13)
                SQL = SQL + MSqlNum(TblCons("TransfSaldoIcms")) + ", " + Chr(13)
                SQL = SQL + MSqlStr("RECEBIMENTO DE TRANSFERENCIA DE SALDO CREDOR DA EMPRESA " + PFormat(TblCons("EmpEnvia"), "##") + " PARA A " + PFormat(TblCons("Empresa"), "##") + ", NOTA " + TblCons("Documento") + ", VALOR " + Trim(PFormat(TblCons("TransfSaldoIcms"), "999999#,##"))) + ", " + Chr(13)
                SQL = SQL + MSqlStr("X") + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '*******************************************************************************************************************
                '007.30
                SQL = " INSERT INTO LivCodApuracaoTransGia (" + Chr(13)
                SQL = SQL + "Empresa" + ", " + Chr(13)
                SQL = SQL + "MesAno" + ", " + Chr(13)
                SQL = SQL + "DataNota" + ", " + Chr(13)
                SQL = SQL + "ValTrans" + ", " + Chr(13)
                SQL = SQL + "Descricao" + ", " + Chr(13)
                SQL = SQL + "CodSubItem" + ", " + Chr(13)
                SQL = SQL + "IE" + ") " + Chr(13)
                SQL = SQL + "VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblCons("Empresa")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(Format(TblCons("Data"), "MMYY")) + ", " + Chr(13)
                SQL = SQL + MSqlDat(TblCons("Data")) + ", " + Chr(13)
                SQL = SQL + MSqlNum(TblCons("TransfSaldoIcms")) + ", " + Chr(13)
                SQL = SQL + MSqlStr("LANCAMENTO DE CREDITO, TRANSFERENCIA DE CREDITO DE ICMS") + ", " + Chr(13)
                SQL = SQL + MSqlStr("007.30") + ", " + Chr(13)
                SQL = SQL + MSqlStr(TblCons("Inscricao")) + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
            TblCons.MoveNext
        Wend
    End If
    Gravar_Tabela
    DisplayItem
    CmdSped_Click
    CmdSpedOk_Click
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub




