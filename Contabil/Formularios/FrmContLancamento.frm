VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FrmContLancamento 
   Caption         =   "Cadastro de Lançamentos Contábeis"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   390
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
   Icon            =   "FrmContLancamento.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FraPrincipal 
      Height          =   5895
      Left            =   60
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.CommandButton Command1 
         Caption         =   "Converter"
         Height          =   240
         Left            =   0
         TabIndex        =   153
         Top             =   0
         Visible         =   0   'False
         Width           =   1200
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10650
         TabIndex        =   99
         ToolTipText     =   "Efetivar"
         Top             =   4500
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmContLancamento.frx":08CA
      End
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4275
         Left            =   90
         TabIndex        =   1
         Top             =   210
         Width           =   11085
         _ExtentX        =   19553
         _ExtentY        =   7541
         _Version        =   393216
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
         TabCaption(0)   =   "Cadastros"
         TabPicture(0)   =   "FrmContLancamento.frx":11A4
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "LblTipoMovimentoDescricao"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "Label1"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "LblRegistro"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "LblData"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "LblLote"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "LblDebite"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "LblDebiteDescricao"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "LblHistorico"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "LblValor"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "LblEfetivado"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "LblCrediteDescricao"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "LblCredite"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "Label2"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "Label3"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "LblOrigem"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).Control(15)=   "LblSigla"
         Tab(0).Control(15).Enabled=   0   'False
         Tab(0).Control(16)=   "LblSiglaDescricao"
         Tab(0).Control(16).Enabled=   0   'False
         Tab(0).Control(17)=   "CmdProximoLote"
         Tab(0).Control(17).Enabled=   0   'False
         Tab(0).Control(18)=   "CmdLctoLote"
         Tab(0).Control(18).Enabled=   0   'False
         Tab(0).Control(19)=   "TxtTipoMovimento"
         Tab(0).Control(19).Enabled=   0   'False
         Tab(0).Control(20)=   "TxtRegistro"
         Tab(0).Control(20).Enabled=   0   'False
         Tab(0).Control(21)=   "TxtData"
         Tab(0).Control(21).Enabled=   0   'False
         Tab(0).Control(22)=   "TxtLote"
         Tab(0).Control(22).Enabled=   0   'False
         Tab(0).Control(23)=   "TxtDebite"
         Tab(0).Control(23).Enabled=   0   'False
         Tab(0).Control(24)=   "TxtHistoricoCodigo"
         Tab(0).Control(24).Enabled=   0   'False
         Tab(0).Control(25)=   "TxtHistorico"
         Tab(0).Control(25).Enabled=   0   'False
         Tab(0).Control(26)=   "TxtValor"
         Tab(0).Control(26).Enabled=   0   'False
         Tab(0).Control(27)=   "TxtEfetivado"
         Tab(0).Control(27).Enabled=   0   'False
         Tab(0).Control(28)=   "TxtCredite"
         Tab(0).Control(28).Enabled=   0   'False
         Tab(0).Control(29)=   "TxtVinculado"
         Tab(0).Control(29).Enabled=   0   'False
         Tab(0).Control(30)=   "TxtRateio"
         Tab(0).Control(30).Enabled=   0   'False
         Tab(0).Control(31)=   "FraRegNavegaBase"
         Tab(0).Control(31).Enabled=   0   'False
         Tab(0).Control(32)=   "ChkLimpar"
         Tab(0).Control(32).Enabled=   0   'False
         Tab(0).Control(33)=   "FraCCPadrao"
         Tab(0).Control(33).Enabled=   0   'False
         Tab(0).Control(34)=   "TxtOrigem"
         Tab(0).Control(34).Enabled=   0   'False
         Tab(0).Control(35)=   "TxtSigla"
         Tab(0).Control(35).Enabled=   0   'False
         Tab(0).Control(36)=   "FraLctoLote"
         Tab(0).Control(36).Enabled=   0   'False
         Tab(0).Control(37)=   "FraLoteTotal"
         Tab(0).Control(37).Enabled=   0   'False
         Tab(0).ControlCount=   38
         TabCaption(1)   =   "Vínculos"
         TabPicture(1)   =   "FrmContLancamento.frx":11C0
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FraVinculoPrincipal"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).Control(1)=   "FraConsulta"
         Tab(1).Control(1).Enabled=   0   'False
         Tab(1).ControlCount=   2
         TabCaption(2)   =   "Centros de Custo"
         TabPicture(2)   =   "FrmContLancamento.frx":11DC
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "FraCCustoPrincipal"
         Tab(2).ControlCount=   1
         Begin VB.Frame FraLoteTotal 
            Caption         =   "Total do Lote :"
            Height          =   1245
            Left            =   6600
            TabIndex        =   145
            Top             =   990
            Visible         =   0   'False
            Width           =   1905
            Begin VB.Label LblLoteTotalMes 
               Alignment       =   1  'Right Justify
               BorderStyle     =   1  'Fixed Single
               Height          =   255
               Index           =   1
               Left            =   550
               TabIndex        =   151
               Top             =   655
               Width           =   1300
            End
            Begin VB.Label LblLoteTotalAno 
               AutoSize        =   -1  'True
               Caption         =   "Ano:"
               Height          =   210
               Index           =   0
               Left            =   180
               TabIndex        =   150
               Top             =   915
               Width           =   345
            End
            Begin VB.Label LblLoteTotalAno 
               Alignment       =   1  'Right Justify
               BorderStyle     =   1  'Fixed Single
               Height          =   255
               Index           =   1
               Left            =   550
               TabIndex        =   149
               Top             =   910
               Width           =   1300
            End
            Begin VB.Label LblLoteTotalMes 
               AutoSize        =   -1  'True
               Caption         =   "Mês:"
               Height          =   210
               Index           =   0
               Left            =   180
               TabIndex        =   148
               Top             =   655
               Width           =   345
            End
            Begin VB.Image CmdLoteTotal 
               Height          =   230
               Left            =   1410
               Picture         =   "FrmContLancamento.frx":11F8
               Stretch         =   -1  'True
               Top             =   0
               Width           =   435
            End
            Begin VB.Label LblLoteTotalDia 
               Alignment       =   1  'Right Justify
               BorderStyle     =   1  'Fixed Single
               Height          =   255
               Index           =   1
               Left            =   550
               TabIndex        =   147
               Top             =   400
               Width           =   1300
            End
            Begin VB.Label LblLoteTotalDia 
               AutoSize        =   -1  'True
               Caption         =   "Dia:"
               Height          =   210
               Index           =   0
               Left            =   180
               TabIndex        =   146
               Top             =   400
               Width           =   270
            End
         End
         Begin VB.Frame FraLctoLote 
            Height          =   3285
            Left            =   6900
            TabIndex        =   119
            Top             =   540
            Visible         =   0   'False
            Width           =   10845
            Begin VB.Frame FraLotePrincipal 
               Caption         =   "FraLotePrincipal"
               Height          =   3105
               Left            =   210
               TabIndex        =   120
               Top             =   180
               Width           =   10500
               Begin VB.Frame FraLote 
                  Caption         =   "FraLote"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   121
                  Top             =   150
                  Width           =   10300
                  Begin VB.HScrollBar ScrollLote 
                     Height          =   255
                     LargeChange     =   1100
                     Left            =   2700
                     Max             =   6010
                     SmallChange     =   600
                     TabIndex        =   126
                     Top             =   2340
                     Width           =   7400
                  End
                  Begin VB.Frame FraLoteBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   122
                     Top             =   2300
                     Width           =   1300
                     Begin Threed.SSCommand CmdLote 
                        Height          =   300
                        Index           =   0
                        Left            =   0
                        TabIndex        =   123
                        ToolTipText     =   "Incluir/Alterar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContLancamento.frx":189A
                     End
                     Begin Threed.SSCommand CmdLote 
                        Height          =   300
                        Index           =   1
                        Left            =   300
                        TabIndex        =   124
                        ToolTipText     =   "Excluir"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContLancamento.frx":1BB4
                     End
                     Begin Threed.SSCommand CmdLote 
                        Height          =   300
                        Index           =   2
                        Left            =   600
                        TabIndex        =   125
                        ToolTipText     =   "Classificar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmContLancamento.frx":1D0E
                     End
                  End
                  Begin VB.Frame FraLoteBase 
                     Caption         =   "FraLoteBase"
                     Height          =   2100
                     Left            =   680
                     TabIndex        =   127
                     Top             =   120
                     Width           =   9500
                     Begin VB.Frame FraLoteNavega 
                        Caption         =   "FraLoteNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   128
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridLote 
                           Bindings        =   "FrmContLancamento.frx":22A8
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   129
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
                           ColumnCount     =   8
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
                              DataField       =   "TipoMovimento"
                              Caption         =   "TpMv"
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
                              DataField       =   "Conta"
                              Caption         =   "Conta"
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
                              DataField       =   "DC"
                              Caption         =   "DC"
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
                              DataField       =   "HistoricoCodigo"
                              Caption         =   "Hist"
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
                                 ColumnWidth     =   555,024
                              EndProperty
                              BeginProperty Column01 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   494,929
                              EndProperty
                              BeginProperty Column02 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   750,047
                              EndProperty
                              BeginProperty Column03 
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   4094,929
                              EndProperty
                              BeginProperty Column04 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1200,189
                              EndProperty
                              BeginProperty Column05 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   299,906
                              EndProperty
                              BeginProperty Column06 
                                 Alignment       =   2
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   705,26
                              EndProperty
                              BeginProperty Column07 
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   7994,835
                              EndProperty
                           EndProperty
                        End
                     End
                     Begin VB.Frame FraLoteDados 
                        Caption         =   "                                                                                           FraLoteDados"
                        Height          =   500
                        Left            =   200
                        TabIndex        =   130
                        Top             =   1500
                        Width           =   13300
                        Begin VB.TextBox TxtGridLote 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   7
                           Left            =   2355
                           TabIndex        =   138
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLote 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   6
                           Left            =   2070
                           TabIndex        =   137
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLote 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   5
                           Left            =   1785
                           MaxLength       =   1
                           TabIndex        =   136
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLote 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   4
                           Left            =   1500
                           TabIndex        =   135
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLote 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   3
                           Left            =   1215
                           TabIndex        =   134
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLote 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   2
                           Left            =   930
                           TabIndex        =   133
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLote 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           TabIndex        =   132
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridLote 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   360
                           TabIndex        =   131
                           Top             =   0
                           Width           =   280
                        End
                     End
                  End
                  Begin VB.CommandButton CmdLoteFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLancamento.frx":22C0
                     Style           =   1  'Graphical
                     TabIndex        =   139
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdLotePrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLancamento.frx":2B8A
                     Style           =   1  'Graphical
                     TabIndex        =   140
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdLoteNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLancamento.frx":3454
                     Style           =   1  'Graphical
                     TabIndex        =   141
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdLoteLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmContLancamento.frx":3D1E
                     Style           =   1  'Graphical
                     TabIndex        =   142
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin MSComctlLib.Slider CmdLoteScroll 
                     Height          =   1335
                     Left            =   450
                     TabIndex        =   143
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
         Begin VB.TextBox TxtSigla 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3360
            MaxLength       =   3
            TabIndex        =   10
            Top             =   930
            Width           =   840
         End
         Begin VB.TextBox TxtOrigem 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1800
            MaxLength       =   2
            TabIndex        =   8
            Top             =   920
            Width           =   840
         End
         Begin VB.Frame FraCCPadrao 
            Height          =   2595
            Left            =   8790
            TabIndex        =   21
            Top             =   1170
            Width           =   2145
            Begin VB.TextBox TxtCCDebite 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1140
               MaxLength       =   7
               TabIndex        =   23
               Top             =   180
               Width           =   840
            End
            Begin VB.TextBox TxtCCCredite 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1170
               MaxLength       =   7
               TabIndex        =   26
               Top             =   1440
               Width           =   840
            End
            Begin VB.Label Label8 
               AutoSize        =   -1  'True
               Caption         =   "&C.C. Debite :"
               Height          =   210
               Left            =   90
               TabIndex        =   22
               Top             =   240
               Width           =   885
            End
            Begin VB.Label LblCCDebiteDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               ForeColor       =   &H80000008&
               Height          =   645
               Left            =   90
               TabIndex        =   24
               Top             =   510
               Width           =   1905
            End
            Begin VB.Label LblCCCrediteDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               ForeColor       =   &H80000008&
               Height          =   645
               Left            =   90
               TabIndex        =   27
               Top             =   1770
               Width           =   1905
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               Caption         =   "&C.C. Credite :"
               Height          =   210
               Left            =   90
               TabIndex        =   25
               Top             =   1410
               Width           =   945
            End
         End
         Begin VB.CheckBox ChkLimpar 
            Caption         =   "Limpar o Lançamento ao Gravar"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H8000000D&
            Height          =   315
            Left            =   7890
            TabIndex        =   117
            Top             =   3840
            Value           =   1  'Checked
            Width           =   3045
         End
         Begin VB.Frame FraRegNavegaBase 
            BorderStyle     =   0  'None
            Height          =   495
            Left            =   3600
            TabIndex        =   111
            Top             =   420
            Width           =   2235
            Begin VB.Frame FraRegNavega 
               BorderStyle     =   0  'None
               Height          =   540
               Left            =   210
               TabIndex        =   112
               Top             =   120
               Visible         =   0   'False
               Width           =   1755
               Begin Threed.SSCommand CmdPos 
                  Height          =   300
                  Index           =   3
                  Left            =   1260
                  TabIndex        =   113
                  ToolTipText     =   "Último Registro do Mês"
                  Top             =   0
                  Width           =   375
                  _Version        =   65536
                  _ExtentX        =   670
                  _ExtentY        =   529
                  _StockProps     =   78
                  Caption         =   ">>"
                  ForeColor       =   192
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
               End
               Begin Threed.SSCommand CmdPos 
                  Height          =   300
                  Index           =   2
                  Left            =   885
                  TabIndex        =   114
                  ToolTipText     =   "Próximo"
                  Top             =   0
                  Width           =   375
                  _Version        =   65536
                  _ExtentX        =   670
                  _ExtentY        =   529
                  _StockProps     =   78
                  Caption         =   ">"
                  ForeColor       =   12583104
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
               End
               Begin Threed.SSCommand CmdPos 
                  Height          =   300
                  Index           =   1
                  Left            =   495
                  TabIndex        =   115
                  ToolTipText     =   "Anterior"
                  Top             =   0
                  Width           =   375
                  _Version        =   65536
                  _ExtentX        =   670
                  _ExtentY        =   529
                  _StockProps     =   78
                  Caption         =   "<"
                  ForeColor       =   12582912
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
               End
               Begin Threed.SSCommand CmdPos 
                  Height          =   300
                  Index           =   0
                  Left            =   120
                  TabIndex        =   116
                  ToolTipText     =   "Primeiro Registro do Mês"
                  Top             =   0
                  Width           =   375
                  _Version        =   65536
                  _ExtentX        =   670
                  _ExtentY        =   529
                  _StockProps     =   78
                  Caption         =   "<<"
                  ForeColor       =   32768
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
               End
            End
         End
         Begin VB.Frame FraConsulta 
            Height          =   3255
            Left            =   -69660
            TabIndex        =   103
            Top             =   4020
            Width           =   10635
            Begin VB.CommandButton CmdCancel 
               Caption         =   "&Sair"
               Height          =   650
               Left            =   1380
               Picture         =   "FrmContLancamento.frx":45E8
               Style           =   1  'Graphical
               TabIndex        =   105
               Top             =   2400
               Width           =   7755
            End
            Begin VB.ListBox ListaSistema 
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   11.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1416
               Left            =   1395
               Sorted          =   -1  'True
               TabIndex        =   104
               ToolTipText     =   "Duplo Click para Verificar"
               Top             =   555
               Width           =   5000
            End
            Begin VB.Image Image1 
               BorderStyle     =   1  'Fixed Single
               Height          =   2040
               Left            =   7110
               Picture         =   "FrmContLancamento.frx":4EB2
               Stretch         =   -1  'True
               Top             =   210
               Width           =   1995
            End
            Begin VB.Label Label4 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "CONSULTAR  O SISTEMAS"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000005&
               Height          =   225
               Left            =   1380
               TabIndex        =   106
               Top             =   300
               Width           =   4995
            End
         End
         Begin VB.TextBox TxtRateio 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   315
            Left            =   10500
            Locked          =   -1  'True
            MaxLength       =   1
            TabIndex        =   38
            Top             =   2280
            Width           =   250
         End
         Begin VB.TextBox TxtVinculado 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   315
            Left            =   10500
            Locked          =   -1  'True
            MaxLength       =   1
            TabIndex        =   36
            Top             =   1950
            Width           =   250
         End
         Begin VB.Frame FraVinculoPrincipal 
            Caption         =   "FraVinculoPrincipal"
            Height          =   3105
            Left            =   -74700
            TabIndex        =   39
            Top             =   600
            Width           =   10500
            Begin VB.Frame FraVinculo 
               Caption         =   "FraVinculo"
               Height          =   2800
               Left            =   100
               TabIndex        =   40
               Top             =   150
               Width           =   10300
               Begin VB.CommandButton CmdVinculoLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmContLancamento.frx":589F
                  Style           =   1  'Graphical
                  TabIndex        =   67
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdVinculoNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmContLancamento.frx":6169
                  Style           =   1  'Graphical
                  TabIndex        =   66
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdVinculoPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmContLancamento.frx":6A33
                  Style           =   1  'Graphical
                  TabIndex        =   65
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdVinculoFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmContLancamento.frx":72FD
                  Style           =   1  'Graphical
                  TabIndex        =   64
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.Frame FraVinculoBase 
                  Caption         =   "FraVinculoBase"
                  Height          =   2100
                  Left            =   680
                  TabIndex        =   47
                  Top             =   120
                  Width           =   9500
                  Begin VB.Frame FraVinculoDados 
                     Caption         =   "                                                                                           FraVinculoDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   50
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridVinculo 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   12
                        Left            =   3780
                        MaxLength       =   25
                        TabIndex        =   63
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridVinculo 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   11
                        Left            =   3510
                        MaxLength       =   50
                        TabIndex        =   62
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridVinculo 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        MaxLength       =   5
                        TabIndex        =   51
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridVinculo 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   645
                        MaxLength       =   2
                        TabIndex        =   52
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridVinculo 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   930
                        Locked          =   -1  'True
                        TabIndex        =   53
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridVinculo 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   1215
                        MaxLength       =   16
                        TabIndex        =   54
                        Top             =   0
                        Visible         =   0   'False
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridVinculo 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   4
                        Left            =   1500
                        TabIndex        =   55
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridVinculo 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   5
                        Left            =   1785
                        TabIndex        =   56
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridVinculo 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   6
                        Left            =   2070
                        MaxLength       =   2
                        TabIndex        =   57
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridVinculo 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   7
                        Left            =   2355
                        MaxLength       =   15
                        TabIndex        =   58
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridVinculo 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   8
                        Left            =   2640
                        MaxLength       =   10
                        TabIndex        =   59
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridVinculo 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   9
                        Left            =   2925
                        MaxLength       =   30
                        TabIndex        =   60
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridVinculo 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   10
                        Left            =   3210
                        MaxLength       =   18
                        TabIndex        =   61
                        Top             =   0
                        Width           =   280
                     End
                  End
                  Begin VB.Frame FraVinculoNavega 
                     Caption         =   "FraVinculoNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   48
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridVinculo 
                        Bindings        =   "FrmContLancamento.frx":7BC7
                        Height          =   1425
                        Left            =   120
                        TabIndex        =   49
                        Top             =   255
                        Width           =   18000
                        _ExtentX        =   31750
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
                        ColumnCount     =   13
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
                           DataField       =   "RefReg"
                           Caption         =   "Ref.Reg/ChaveReg"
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
                           DataField       =   "ValorDoc"
                           Caption         =   "Valor Doc"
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
                        BeginProperty Column07 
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
                        BeginProperty Column08 
                           DataField       =   "RefCod"
                           Caption         =   "Ref.Codigo"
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
                           DataField       =   "RefNom"
                           Caption         =   "Ref.Nome/Decrição"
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
                           DataField       =   "RefCpf"
                           Caption         =   "Ref.CnpjCpf/Conta"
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
                        BeginProperty Column11 
                           DataField       =   "RefAux"
                           Caption         =   "Ref.Auxiliar/Observações"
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
                        BeginProperty Column12 
                           DataField       =   "RefTipo"
                           Caption         =   "Ref.Tipo"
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
                              ColumnWidth     =   599,811
                           EndProperty
                           BeginProperty Column01 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   404,787
                           EndProperty
                           BeginProperty Column02 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   3300,095
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   0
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
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   404,787
                           EndProperty
                           BeginProperty Column07 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1200,189
                           EndProperty
                           BeginProperty Column08 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column09 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   3000,189
                           EndProperty
                           BeginProperty Column10 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1800
                           EndProperty
                           BeginProperty Column11 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   5999,812
                           EndProperty
                           BeginProperty Column12 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1995,024
                           EndProperty
                        EndProperty
                     End
                  End
               End
               Begin VB.Frame FraVinculoBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   41
                  Top             =   2300
                  Width           =   1300
                  Begin Threed.SSCommand CmdVinculo 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   42
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmContLancamento.frx":7BDF
                  End
                  Begin Threed.SSCommand CmdVinculo 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   43
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmContLancamento.frx":7EF9
                  End
                  Begin Threed.SSCommand CmdVinculo 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   44
                     ToolTipText     =   "Classificar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmContLancamento.frx":8053
                  End
                  Begin Threed.SSCommand CmdVinculo 
                     Height          =   300
                     Index           =   3
                     Left            =   900
                     TabIndex        =   45
                     ToolTipText     =   "Localizar a Origem"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmContLancamento.frx":85ED
                  End
               End
               Begin VB.HScrollBar ScrollVinculo 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2700
                  Max             =   6010
                  SmallChange     =   600
                  TabIndex        =   46
                  Top             =   2340
                  Width           =   7400
               End
               Begin MSComctlLib.Slider CmdVinculoScroll 
                  Height          =   1335
                  Left            =   450
                  TabIndex        =   101
                  Top             =   420
                  Width           =   285
                  _ExtentX        =   503
                  _ExtentY        =   2355
                  _Version        =   393216
                  OLEDropMode     =   1
                  Orientation     =   1
                  TickStyle       =   3
               End
               Begin VB.Image CmdAjustarVinculo 
                  Height          =   480
                  Index           =   0
                  Left            =   90
                  Picture         =   "FrmContLancamento.frx":8747
                  ToolTipText     =   "Ajustar Valores dos Vínculos Base Empresas das  Referências"
                  Top             =   2250
                  Width           =   480
               End
            End
         End
         Begin VB.TextBox TxtCredite 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   940
            MaxLength       =   7
            TabIndex        =   19
            Top             =   1980
            Width           =   840
         End
         Begin VB.Frame FraCCustoPrincipal 
            Caption         =   "FraCCustoPrincipal"
            Height          =   3105
            Left            =   -74700
            TabIndex        =   68
            Top             =   600
            Width           =   10500
            Begin VB.Frame FraCCusto 
               Caption         =   "FraCCusto"
               Height          =   2800
               Left            =   100
               TabIndex        =   69
               Top             =   150
               Width           =   10300
               Begin VB.HScrollBar ScrollCCusto 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2700
                  Max             =   6010
                  SmallChange     =   600
                  TabIndex        =   74
                  Top             =   2340
                  Width           =   7400
               End
               Begin VB.Frame FraCCustoBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   70
                  Top             =   2300
                  Width           =   1300
                  Begin Threed.SSCommand CmdCCusto 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   71
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmContLancamento.frx":8A51
                  End
                  Begin Threed.SSCommand CmdCCusto 
                     Height          =   300
                     Index           =   1
                     Left            =   270
                     TabIndex        =   72
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmContLancamento.frx":8D6B
                  End
                  Begin Threed.SSCommand CmdCCusto 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   73
                     ToolTipText     =   "Classificar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmContLancamento.frx":8EC5
                  End
               End
               Begin VB.Frame FraCCustoBase 
                  Caption         =   "FraCCustoBase"
                  Height          =   2100
                  Left            =   680
                  TabIndex        =   75
                  Top             =   120
                  Width           =   9500
                  Begin VB.Frame FraCCustoNavega 
                     Caption         =   "FraCCustoNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   76
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridCCusto 
                        Bindings        =   "FrmContLancamento.frx":945F
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   77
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
                           DataField       =   "CCusto"
                           Caption         =   "CCusto"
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
                           DataField       =   "Referencia"
                           Caption         =   "Referência"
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
                           DataField       =   "DC"
                           Caption         =   "DC"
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
                              ColumnWidth     =   599,811
                           EndProperty
                           BeginProperty Column01 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   599,811
                           EndProperty
                           BeginProperty Column02 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   4004,788
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1500,095
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1604,976
                           EndProperty
                           BeginProperty Column05 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   299,906
                           EndProperty
                        EndProperty
                     End
                  End
                  Begin VB.Frame FraCCustoDados 
                     Caption         =   "                                                                                           FraCCustoDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   78
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridCCusto 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   5
                        Left            =   1785
                        TabIndex        =   84
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridCCusto 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   4
                        Left            =   1500
                        TabIndex        =   83
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridCCusto 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   1215
                        Locked          =   -1  'True
                        TabIndex        =   82
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridCCusto 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   930
                        Locked          =   -1  'True
                        TabIndex        =   81
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridCCusto 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   645
                        TabIndex        =   80
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridCCusto 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        TabIndex        =   79
                        Top             =   0
                        Width           =   280
                     End
                  End
               End
               Begin VB.CommandButton CmdCCustoFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmContLancamento.frx":9477
                  Style           =   1  'Graphical
                  TabIndex        =   85
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdCCustoPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmContLancamento.frx":9D41
                  Style           =   1  'Graphical
                  TabIndex        =   86
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdCCustoNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmContLancamento.frx":A60B
                  Style           =   1  'Graphical
                  TabIndex        =   87
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdCCustoLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmContLancamento.frx":AED5
                  Style           =   1  'Graphical
                  TabIndex        =   88
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin MSComctlLib.Slider CmdCCustoScroll 
                  Height          =   1335
                  Left            =   450
                  TabIndex        =   89
                  Top             =   420
                  Width           =   285
                  _ExtentX        =   503
                  _ExtentY        =   2355
                  _Version        =   393216
                  OLEDropMode     =   1
                  Orientation     =   1
                  TickStyle       =   3
               End
               Begin VB.Image CmdAjustarVinculo 
                  Height          =   480
                  Index           =   1
                  Left            =   90
                  Picture         =   "FrmContLancamento.frx":B79F
                  ToolTipText     =   "Ajustar Valores dos Centros de Custos Baseado nos Vínculos Base Empresas"
                  Top             =   2250
                  Width           =   480
               End
            End
         End
         Begin VB.TextBox TxtEfetivado 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   10500
            Locked          =   -1  'True
            MaxLength       =   1
            TabIndex        =   34
            Top             =   1620
            Width           =   250
         End
         Begin VB.TextBox TxtValor 
            Alignment       =   1  'Right Justify
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   1830
            MaxLength       =   16
            TabIndex        =   32
            Top             =   3825
            Width           =   2500
         End
         Begin VB.TextBox TxtHistorico 
            Height          =   1455
            Left            =   1800
            MaxLength       =   512
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   30
            Top             =   2325
            Width           =   6800
         End
         Begin VB.TextBox TxtHistoricoCodigo 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1300
            MaxLength       =   4
            TabIndex        =   29
            Top             =   2325
            Width           =   480
         End
         Begin VB.TextBox TxtDebite 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   940
            MaxLength       =   7
            TabIndex        =   16
            Top             =   1635
            Width           =   840
         End
         Begin VB.TextBox TxtLote 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   9510
            MaxLength       =   6
            TabIndex        =   7
            ToolTipText     =   "[Duplo Click]-Valor Total do Lote"
            Top             =   480
            Width           =   920
         End
         Begin VB.TextBox TxtData 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   7080
            MaxLength       =   10
            TabIndex        =   5
            Top             =   500
            Width           =   1300
         End
         Begin VB.TextBox TxtRegistro 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1800
            MaxLength       =   10
            TabIndex        =   3
            Top             =   500
            Width           =   1500
         End
         Begin VB.TextBox TxtTipoMovimento 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1800
            MaxLength       =   3
            TabIndex        =   13
            Top             =   1275
            Width           =   840
         End
         Begin Threed.SSCommand CmdLctoLote 
            Height          =   1050
            Left            =   240
            TabIndex        =   144
            ToolTipText     =   "Lançamentos em Lote"
            Top             =   2700
            Visible         =   0   'False
            Width           =   1230
            _Version        =   65536
            _ExtentX        =   2170
            _ExtentY        =   1852
            _StockProps     =   78
            AutoSize        =   1
            Picture         =   "FrmContLancamento.frx":BAA9
         End
         Begin Threed.SSCommand CmdProximoLote 
            Height          =   300
            Left            =   10530
            TabIndex        =   152
            ToolTipText     =   "Próximo Lote"
            Top             =   480
            Width           =   300
            _Version        =   65536
            _ExtentX        =   529
            _ExtentY        =   529
            _StockProps     =   78
            BevelWidth      =   0
            Picture         =   "FrmContLancamento.frx":161BB
         End
         Begin VB.Label LblSiglaDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   4245
            TabIndex        =   11
            Top             =   930
            Width           =   6615
         End
         Begin VB.Label LblSigla 
            AutoSize        =   -1  'True
            Caption         =   "&Sigla :"
            Height          =   210
            Left            =   2850
            TabIndex        =   9
            Top             =   930
            Width           =   435
         End
         Begin VB.Label LblOrigem 
            AutoSize        =   -1  'True
            Caption         =   "&Empresa Origem :"
            Height          =   210
            Left            =   270
            TabIndex        =   118
            Top             =   960
            Width           =   1275
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Rateio :"
            ForeColor       =   &H00C00000&
            Height          =   210
            Left            =   9405
            TabIndex        =   37
            Top             =   2370
            Width           =   540
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Vinculado :"
            ForeColor       =   &H000000C0&
            Height          =   210
            Left            =   9405
            TabIndex        =   35
            Top             =   2040
            Width           =   810
         End
         Begin VB.Label LblCredite 
            AutoSize        =   -1  'True
            Caption         =   "&Credite :"
            Height          =   210
            Left            =   270
            TabIndex        =   18
            Top             =   1980
            Width           =   600
         End
         Begin VB.Label LblCrediteDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H80000008&
            Height          =   315
            Left            =   1800
            TabIndex        =   20
            Top             =   1980
            Width           =   6800
         End
         Begin VB.Label LblEfetivado 
            AutoSize        =   -1  'True
            Caption         =   "Efetivado :"
            Height          =   210
            Left            =   9405
            TabIndex        =   33
            Top             =   1650
            Width           =   765
         End
         Begin VB.Label LblValor 
            AutoSize        =   -1  'True
            Caption         =   "&Valor Lançamento :"
            Height          =   210
            Left            =   270
            TabIndex        =   31
            Top             =   3825
            Width           =   1410
         End
         Begin VB.Label LblHistorico 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "&Histórico :"
            Height          =   210
            Left            =   270
            TabIndex        =   28
            Top             =   2325
            Width           =   735
         End
         Begin VB.Label LblDebiteDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H80000008&
            Height          =   315
            Left            =   1800
            TabIndex        =   17
            Top             =   1635
            Width           =   6800
         End
         Begin VB.Label LblDebite 
            AutoSize        =   -1  'True
            Caption         =   "&Debite :"
            Height          =   210
            Left            =   270
            TabIndex        =   15
            Top             =   1635
            Width           =   540
         End
         Begin VB.Label LblLote 
            AutoSize        =   -1  'True
            Caption         =   "&Lote :"
            Height          =   210
            Left            =   9060
            TabIndex        =   6
            Top             =   495
            Width           =   405
         End
         Begin VB.Label LblData 
            AutoSize        =   -1  'True
            Caption         =   "&Data :"
            Height          =   210
            Left            =   6480
            TabIndex        =   4
            Top             =   480
            Width           =   420
         End
         Begin VB.Label LblRegistro 
            AutoSize        =   -1  'True
            Caption         =   "&Registro :"
            Height          =   210
            Left            =   270
            TabIndex        =   2
            Top             =   500
            Width           =   690
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "&Tipo Movimento :"
            Height          =   210
            Left            =   270
            TabIndex        =   12
            Top             =   1275
            Width           =   1200
         End
         Begin VB.Label LblTipoMovimentoDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2685
            TabIndex        =   14
            Top             =   1275
            Width           =   5895
         End
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   90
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
         TabIndex        =   91
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContLancamento.frx":16755
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   92
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContLancamento.frx":16EA7
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   93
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
         TabIndex        =   94
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContLancamento.frx":175F9
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   95
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContLancamento.frx":17D4B
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   210
         Left            =   5535
         TabIndex        =   96
         Top             =   5220
         Value           =   -1  'True
         Width           =   1200
      End
      Begin VB.OptionButton OptData 
         Caption         =   "Data"
         Height          =   210
         Left            =   7360
         TabIndex        =   97
         Top             =   5220
         Width           =   1200
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10920
         Top             =   5580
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
      Begin VB.OptionButton OptLote 
         Caption         =   "Lote"
         Height          =   210
         Left            =   8940
         TabIndex        =   98
         Top             =   5220
         Width           =   1200
      End
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   30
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
               Picture         =   "FrmContLancamento.frx":1849D
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLancamento.frx":187B9
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLancamento.frx":18AD5
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLancamento.frx":18DF1
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLancamento.frx":196CD
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLancamento.frx":199E9
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLancamento.frx":19E3D
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLancamento.frx":1A291
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLancamento.frx":1A5AD
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLancamento.frx":1A8C7
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin MSComDlg.CommonDialog CdlAbrir 
         Left            =   630
         Top             =   5580
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         CancelError     =   -1  'True
      End
      Begin VB.Label LblCCCre 
         Alignment       =   2  'Center
         BackColor       =   &H00FF0000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblCCCre"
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
         Height          =   255
         Left            =   8025
         TabIndex        =   110
         ToolTipText     =   "Click para Jogar como Valor do Lançamento"
         Top             =   4800
         Width           =   2620
      End
      Begin VB.Label LblCCDeb 
         Alignment       =   2  'Center
         BackColor       =   &H000000C0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblCCDeb"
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
         Height          =   255
         Left            =   5370
         TabIndex        =   109
         ToolTipText     =   "Click para Jogar como Valor do Lançamento"
         Top             =   4800
         Width           =   2620
      End
      Begin VB.Label LblVinculo 
         Alignment       =   2  'Center
         BackColor       =   &H0000FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblVinculo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2700
         TabIndex        =   108
         ToolTipText     =   "Click para Jogar como Valor do Lançamento"
         Top             =   4800
         Width           =   2620
      End
      Begin VB.Label LblTotal 
         Alignment       =   2  'Center
         BackColor       =   &H00008000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblTotal"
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
         Height          =   255
         Left            =   50
         TabIndex        =   107
         Top             =   4800
         Width           =   2620
      End
      Begin VB.Label LblDados 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   45
         TabIndex        =   102
         Top             =   4500
         Width           =   10610
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   100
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
            Key             =   "CmdExcel"
            Object.ToolTipText     =   "Importação de Arquivo Excel"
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
Attribute VB_Name = "FrmContLancamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim BuscaVinculo  As String
Dim BuscaVinculoOk  As String
Dim ChecadoOk As Boolean
Dim CrediteAnterior As String
Dim DebiteAnterior As String
Dim F1 As Boolean
Dim Opcao As String
Dim Registro As String
Dim TabelaCriada As String
Dim TblContLancamento As Recordset
Dim TblContLancamentoAux As Recordset
Dim TblContLancamentoNavega As Recordset
Dim TipoMovimentoAnterior As String
Dim TipoReferencia As String
Dim ValorAnterior As String
Dim MudouValorBase As Boolean
Dim ClickNavega As Boolean
Dim BloqueioOk As Boolean
'************************************************** CCUSTO ***********************************************************************
Dim ColunaCCustoSel As String
Dim WithEvents TblGridContLancamentoCCusto As Recordset
Attribute TblGridContLancamentoCCusto.VB_VarHelpID = -1
'************************************************** VINCULO **********************************************************************
Dim ColunaVinculoSel As String
Dim WithEvents TblGridContLancamentoVinculo As Recordset
Attribute TblGridContLancamentoVinculo.VB_VarHelpID = -1
'************************************************** LOTE *************************************************************************
Dim ColunaLoteSel As String
Dim WithEvents TblGridContLancamentoLote As Recordset
Attribute TblGridContLancamentoLote.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    BloqueioOk = False
    '****************************************************************************************************************************
    GeraNomeTabelaDestinatario
    '********************************************* CCUSTO ***********************************************************************
    TabelaTmp = "ContLancamentoCCustoTmp"
    IndiceTmp = "Registro,Sequencia"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '********************************************* CCUSTO ***********************************************************************
    Set TblGridContLancamentoCCusto = New Recordset
    '********************************************* VINCULO **********************************************************************
    TabelaTmp = "ContLancamentoVinculoTmp"
    IndiceTmp = "Registro,Sequencia"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '********************************************* VINCULO **********************************************************************
    Set TblGridContLancamentoVinculo = New Recordset
    '************************************************** LOTE ********************************************************************
        TabelaTmp = "ContLancamentoLoteTmp"
        IndiceTmp = "Registro, Sequencia"
        If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
            MsgBox "Tabela não criada.", vbCritical, TabelaTmp
            End
        End If
    '************************************************** LOTE ********************************************************************
    Set TblGridContLancamentoLote = New Recordset
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    Me.Show: DoEvents
    '****************************************************************************************************************************
    FraConsulta.Left = 230
    FraConsulta.Top = 600
    '****************************************************************************************************************************
    FraLctoLote.Left = 120
    FraLctoLote.Top = 870
    ChkLimpar.Visible = False
    ChkLimpar.Value = 1
    '****************************************************************************************************************************
    FraLoteTotal.Left = 8900
    FraLoteTotal.Top = 810
    FraCCPadrao.Visible = False
    '****************************************************************************************************************************
    FraCCPadrao.Visible = False
    '****************************************************************************************************************************
    PosicionarGrid
    Ativa_Botao
    '****************************************************************************************************************************
    If TabelaExiste("VI_SL_SUPERUS") Then
        CmdVinculo(3).Visible = False
    End If
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       Me.Hide
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Me.Show
       Unload Me
       Exit Sub
    End If
    '****************************************************************************************************************************
    CCusto00000
    '****************************************************************************************************************************
   'ImportarTxt
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub FraPrincipal_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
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
    OptData.Visible = False
    OptLote.Visible = False
    OptRegistro.Value = False
    OptData.Value = False
    OptLote.Value = False
    Limpa_Campos
    Desativa_Campos
    FraRegNavega.Visible = False
    ChkLimpar.Visible = False
    ChkLimpar.Value = 1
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
    TxtData.Enabled = True
    TxtLote.Enabled = True
    TxtDebite.Enabled = True
    TxtTipoMovimento.Enabled = True
    TxtSigla.Enabled = True
    TxtCredite.Enabled = True
    TxtHistoricoCodigo.Enabled = True
    TxtHistorico.Enabled = True
    TxtValor.Enabled = True
    TxtEfetivado.Enabled = True
    FraRegNavega.Visible = False
    FraCCPadrao.Visible = False
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtData.Enabled = False
    TxtLote.Enabled = False
    TxtDebite.Enabled = False
    TxtTipoMovimento.Enabled = False
    TxtSigla.Enabled = False
    TxtCredite.Enabled = False
    TxtHistoricoCodigo.Enabled = False
    TxtHistorico.Enabled = False
    TxtValor.Enabled = False
    TxtEfetivado.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    If TblContLancamento("Registro") = "" Then Exit Sub
    ScreeOk = False: If Screen.MousePointer = vbHourglass Then ScreeOk = True
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Limpa_Campos
    SQL = "SELECT * FROM ContLancamento WHERE Registro = " + MSqlStr(TblContLancamento("Registro"))
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblContLancamentoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblContLancamentoAux("Registro"))) Then TxtRegistro = Trim(TblContLancamentoAux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblContLancamentoAux("Data"))) Then TxtData = Trim(TblContLancamentoAux("Data")) Else TxtData = ""
    If Not (IsNull(TblContLancamentoAux("Lote"))) Then TxtLote = Trim(TblContLancamentoAux("Lote")) Else TxtLote = ""
    If Not (IsNull(TblContLancamentoAux("Origem"))) Then TxtOrigem = Trim(TblContLancamentoAux("Origem")) Else TxtOrigem = ""
    If Not (IsNull(TblContLancamentoAux("Debite"))) Then TxtDebite = Trim(TblContLancamentoAux("Debite")) Else TxtDebite = ""
    If Not (IsNull(TblContLancamentoAux("TipoMovimento"))) Then TxtTipoMovimento = Trim(TblContLancamentoAux("TipoMovimento")) Else TxtTipoMovimento = ""
    If Not (IsNull(TblContLancamentoAux("Sigla"))) Then TxtSigla = Trim(TblContLancamentoAux("Sigla")) Else TxtSigla = ""
    If Not (IsNull(TblContLancamentoAux("Credite"))) Then TxtCredite = Trim(TblContLancamentoAux("Credite")) Else TxtCredite = ""
    If Not (IsNull(TblContLancamentoAux("HistoricoCodigo"))) Then TxtHistoricoCodigo = Trim(TblContLancamentoAux("HistoricoCodigo")) Else TxtHistoricoCodigo = ""
    If Not (IsNull(TblContLancamentoAux("Historico"))) Then TxtHistorico = Trim(TblContLancamentoAux("Historico")) Else TxtHistorico = ""
    If Not (IsNull(TblContLancamentoAux("Valor"))) Then MascTip = "999999999999#,##": MascCpo = MVal(TblContLancamentoAux("Valor")): Mascara: TxtValor = MascRet
    If Not (IsNull(TblContLancamentoAux("Efetivado"))) Then TxtEfetivado = Trim(TblContLancamentoAux("Efetivado")) Else TxtEfetivado = ""
    If Not (IsNull(TblContLancamentoAux("Vinculado"))) Then TxtVinculado = Trim(TblContLancamentoAux("Vinculado")) Else TxtVinculado = ""
    If Not (IsNull(TblContLancamentoAux("Rateio"))) Then TxtRateio = Trim(TblContLancamentoAux("Rateio")) Else TxtRateio = ""
    '****************************************************************************************************************************
    DescricaoDebite
    DescricaoCredite
    DescricaoTipoMovimento
    DescricaoSigla
    DescricaoHistoricocodigo
    '****************************************************************************************************************************
    Registro = TxtRegistro
    DebiteAnterior = TxtDebite
    CrediteAnterior = TxtCredite
    TipoMovimentoAnterior = TxtTipoMovimento
    ValorAnterior = TxtValor
    DescricaoDados
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DisplayVinculo
    DisplayCCusto
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DisplayTotLcto
    '****************************************************************************************************************************
    DisplayLote
    '****************************************************************************************************************************
     MascTip = "999999999999#,##": MascCpo = TxtValor: Mascara: TxtValor = MascRet
        '************************************************************************************************************************
        DescricaoDados
        '************************************************************************************************************************
        DisplayTotLcto
        '************************************************************************************************************************
        DisplaySaldo
        '************************************************************************************************************************
    If ScreeOk = False Then Screen.MousePointer = 0
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtRegistro Then Exit Sub
    TabelaCriada = TxtRegistro
    '********************************************* CCUSTO ***********************************************************************
    SQL = "DELETE ContLancamentoCCustoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContLancamentoCCustoTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContLancamentoCCusto " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '********************************************* VINCULO **********************************************************************
    SQL = "DELETE ContLancamentoVinculoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContLancamentoVinculoTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContLancamentoVinculo " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '********************************************* LOTE *************************************************************************
    SQL = "DELETE ContLancamentoLoteTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContLancamentoLoteTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContLancamentoLote " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro.Text)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
Private Sub DescricaoDados()
    LblDados.Caption = "REGISTRO : " + TxtRegistro + "                DATA : " + TxtData + "                   VALOR : " + TxtValor + Chr(13)
    LblDados.Caption = LblDados.Caption + "HISTÓRICO : " + TxtHistorico
End Sub
Private Sub Gravar_Tabela()
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TblWorkEmp("Empresa"): CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "##########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Lote": CpoTxt(NCpo) = TxtLote: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Debite": CpoTxt(NCpo) = TxtDebite: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TxtTipoMovimento: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Sigla": CpoTxt(NCpo) = TxtSigla: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: Cpo(NCpo) = "Credite": CpoTxt(NCpo) = TxtCredite: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "HistoricoCodigo": CpoTxt(NCpo) = TxtHistoricoCodigo: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Historico": CpoTxt(NCpo) = TxtHistorico: CpoMas(NCpo) = "A512"
    NCpo = NCpo + 1: Cpo(NCpo) = "Valor": CpoTxt(NCpo) = TxtValor: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Efetivado": CpoTxt(NCpo) = TxtEfetivado: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vinculado": CpoTxt(NCpo) = TxtVinculado: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Rateio": CpoTxt(NCpo) = TxtRateio: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Origem": CpoTxt(NCpo) = TxtOrigem: CpoMas(NCpo) = "##"
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        '********************************************* INTEGRAÇÃO *******************************************************************
        SQL = "UPDATE " + CaminhoSistemaTerceiros + ".TB_SL_LANCCONT_CAPA SET " + Chr(13)
        SQL = SQL + " Efetivado = NULL" + Chr(13)
        SQL = SQL + " WHERE Efetivado = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '********************************************* CCUSTO ***********************************************************************
        SQL = "DELETE ContLancamentoCCusto WHERE Registro = " + MSqlStr(TxtRegistro)
        SQL = SQL + " AND  Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '********************************************* VINCULO **********************************************************************
        SQL = "DELETE ContLancamentoVinculo WHERE Registro = " + MSqlStr(TxtRegistro)
        SQL = SQL + " AND  Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "DELETE ContLancamento WHERE Registro = " + MSqlStr(TxtRegistro)
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        CmdPosMinMax
        '****************************************************************************************************************************
        Vinculo_ContLancamento (TblWorkEmp("Data"))
        '****************************************************************************************************************************
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        Arquivo.BeginTrans
        '************************************************************************************************************************
        Mult = False
10
        SQL = "SELECT * FROM ContLancamento WHERE Registro = " + MSqlStr(TxtRegistro)
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            TxtRegistro = PSqlRegSeq("ContLancamento", TblWorkEmp("Empresa"), True)
            CpoTxt(2) = TxtRegistro
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO ContLancamento(" + Chr(13)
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
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = MSqlStr(Trim(MascRet))
                    SQL = SQL + CpoDad
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + CpoTxt(A) + AspTip
                    SQL = SQL + CpoDad
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                    SQL = SQL + CpoDad
                End If
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        If Mult = True Then MsgBox "Registro Alterado ...", vbExclamation, "Atenção"
        If Mult = True Then
            '************************************* CCUSTO ***********************************************************************
            SQL = "UPDATE ContLancamentoCCustoTmp SET Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '************************************* VINCULO **********************************************************************
            SQL = "UPDATE ContLancamentoVinculoTmp SET Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
        End If
        '***************************************** CCUSTO ***********************************************************************
        SQL = "INSERT INTO ContLancamentoCCusto "
        SQL = SQL + " SELECT * FROM ContLancamentoCCustoTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '***************************************** VINCULO **********************************************************************
        SQL = "INSERT INTO ContLancamentoVinculo "
        SQL = SQL + " SELECT * FROM ContLancamentoVinculoTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Set TblConsLock = Nothing
        Arquivo.CommitTrans
        '************************************************************************************************************************
        Vinculo_ContLancamento (TblWorkEmp("Data"))
        '************************************************************************************************************************
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE ContLancamento SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = MSqlStr(MascRet)
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + Trim(CpoTxt(A)) + AspTip
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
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
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '********************************************* CCUSTO ***********************************************************************
        SQL = "DELETE ContLancamentoCCusto WHERE Registro = " + MSqlStr(TxtRegistro)
        SQL = SQL + " AND  Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '********************************************* VINCULO **********************************************************************
        SQL = "DELETE ContLancamentoVinculo WHERE Registro = " + MSqlStr(TxtRegistro)
        SQL = SQL + " AND  Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '***************************************** CCUSTO ***********************************************************************
        SQL = "INSERT INTO ContLancamentoCCusto "
        SQL = SQL + " SELECT * FROM ContLancamentoCCustoTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '***************************************** VINCULO **********************************************************************
        SQL = "INSERT INTO ContLancamentoVinculo "
        SQL = SQL + " SELECT * FROM ContLancamentoVinculoTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        Vinculo_ContLancamento (TblWorkEmp("Data"))
        '****************************************************************************************************************************
        Screen.MousePointer = 0
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtRegistro = "" Then Exit Sub
    '************************************************************************************************************************
    AjustaCCusto_Vinculo
    '************************************************************************************************************************
    DisplaySaldo
    '************************************************************************************************************************
    For A = 0 To 5
        TxtGridCCusto(A) = ""
    Next A
    For A = 0 To 12
        TxtGridVinculo(A) = ""
    Next A
    For A = 0 To 7
        TxtGridLote(A) = ""
    Next A
    If FraLctoLote.Visible = True Then
       DisplayLote
       If MVal(LblCCDeb) <> MVal(LblCCCre) Then
          MsgBox "   LOTE NÃO FECHADO" + Chr(13) + Chr(13) + "DÉBITO diferente CRÉDITO", vbInformation, "Atenção"
          CmdLote_Click (0)
          Exit Sub
       End If
       Gravar.Enabled = True
       Gravar.SetFocus
       Exit Sub
    End If
    Botao_Gravar
End Sub
Private Sub DisplayTotLcto()
    LblTotal.Caption = "LANCAMENTO:" + MFormat(MVal(TxtValor), "999999999999#,##")
End Sub
Private Sub DisplayTotVinc()
    '****************************************************************************************************************************
    TotVinc = 0
    SQL = "SELECT Valor FROM ContLancamentoVinculoTmp" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    While Not (TblCons.EOF)
        TotVinc = TotVinc + TblCons("Valor")
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LblVinculo.Caption = "VÍNCULO:" + MFormat(TotVinc, "999999999999#,##")
End Sub
Private Sub DisplayTotCC()
    TotCcDB = 0
    TotCcCr = 0
    SQL = "SELECT Valor,DC FROM ContLancamentoCCustoTmp WHERE Registro =  " + MSqlStr(TxtRegistro)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    While Not (TblCons.EOF)
        If TblCons("DC") = "D" Then TotCcDB = TotCcDB + TblCons("Valor")
        If TblCons("DC") = "C" Then TotCcCr = TotCcCr + TblCons("Valor")
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LblCCDeb.Caption = "CC DEBITO:" + MFormat(TotCcDB, "999999999999#,##")
    LblCCCre.Caption = "CC CRÉDITO:" + MFormat(TotCcCr, "999999999999#,##")
    '****************************************************************************************************************************
End Sub
Private Sub LblVinculo_Click()
    If MVal(TxtValor) = MVal(MRight(LblVinculo, ":")) Then Exit Sub
    Me.Hide
    Msg = MsgBox("ASSUMIR R$" + MRight(LblVinculo, ":") + Chr(13) + Chr(13) + " PARA VALOR DO LANÇAMENTO ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção!")
    Me.Show: DoEvents
    If Msg = vbYes Then
        TxtValor = MVal(MRight(LblVinculo, ":"))
        DisplayTotLcto
    End If
End Sub
Private Sub LblCCDeb_Click()
    If MVal(TxtValor) = MVal(MRight(LblCCDeb, ":")) Then Exit Sub
    Me.Hide
    Msg = MsgBox("ASSUMIR R$" + MRight(LblCCDeb, ":") + Chr(13) + Chr(13) + " PARA VALOR DO LANÇAMENTO ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção!")
    Me.Show: DoEvents
    If Msg = vbYes Then
        TxtValor = MVal(MRight(LblCCDeb, ":"))
        DisplayTotLcto
    End If
End Sub
Private Sub LblCCCre_Click()
    If MVal(TxtValor) = MVal(MRight(LblCCCre, ":")) Then Exit Sub
    Me.Hide
    Msg = MsgBox("ASSUMIR R$" + MRight(LblCCCre, ":") + Chr(13) + Chr(13) + " PARA VALOR DO LANÇAMENTO ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção!")
    Me.Show: DoEvents
    If Msg = vbYes Then
        TxtValor = MVal(MRight(LblCCCre, ":"))
        DisplayTotLcto
    End If
End Sub
Private Sub CmdAjustarVinculo_Click(Index As Integer)
    For A = 0 To 12
        TxtGridVinculo(A) = ""
    Next A
    '****************************************************************************************************************************
    For A = 0 To 5
        TxtGridCCusto(A) = ""
    Next A
    '****************************************************************************************************************************
    If Index = 0 Then
        Dim VrEmpCC(99) As Double
        Dim VrEmpVinc(99) As Double
        '****************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '****************************************************************************************************************************
        SQL = "DELETE ContLancamentoVinculoTmp WHERE Tipo  = " + MSqlStr("00")
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************
        SQL = "UPDATE ContLancamentoVinculoTmp SET Valor = ABS(ROUND(Valor,2))"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************
        SQL = " SELECT SUBSTR(C.Referencia,1,2) AS Empresa , SUM(DECODE(DC,'C',V.Valor,-V.Valor)) AS Valor" + Chr(13)
        SQL = SQL + "  FROM  ContLancamentoCCustoTmp V,CadCCusto C" + Chr(13)
        SQL = SQL + "  WHERE V.CCusto = C.Codigo" + Chr(13)
        SQL = SQL + "  AND   V.CCusto <> " + MSqlStr("00000") + Chr(13)
        SQL = SQL + "  GROUP BY SUBSTR(C.Referencia,1,2)"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        While Not (TblCons.EOF)
            VrEmpCC(TblCons("Empresa")) = Abs(TblCons("Valor"))
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
        '****************************************************************************************************************************
        SQL = " SELECT EmprReg AS Empresa , SUM(Valor) AS Valor" + Chr(13)
        SQL = SQL + "  FROM  ContLancamentoVinculoTmp "
        SQL = SQL + "  GROUP BY EmprReg "
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        While Not (TblCons.EOF)
            VrEmpVinc(TblCons("Empresa")) = Abs(TblCons("Valor"))
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
        '****************************************************************************************************************************
        For A = 1 To 99
            If VrEmpCC(A) <> VrEmpVinc(A) Then
                If VrEmpCC(A) = 0 And VrEmpVinc(A) <> 0 Then
                    '****************************************************************************************************************
                    SQL = "DELETE ContLancamentoVinculoTmp WHERE EmprReg = " + MSqlStr(MFormat(A, "##"))
                    AbreTabela.SqlSELECT (SQL)
                    '****************************************************************************************************************
                End If
                If VrEmpCC(A) <> 0 And VrEmpVinc(A) = 0 And MNull(TxtRegistro) <> "" Then
                    '****************************************************************************************************************
                    SQL = "INSERT INTO ContLancamentoVinculoTmp (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "Tipo" + ", " + Chr(13)
                    SQL = SQL + "RefReg" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "ValorDoc" + ", " + Chr(13)
                    SQL = SQL + "EmprReg" + ", " + Chr(13)
                    SQL = SQL + "Documento" + ", " + Chr(13)
                    SQL = SQL + "RefCod" + ", " + Chr(13)
                    SQL = SQL + "RefNom" + ", " + Chr(13)
                    SQL = SQL + "RefCpf" + ", " + Chr(13)
                    SQL = SQL + "RefAux" + ", " + Chr(13)
                    SQL = SQL + "RefTipo" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)                'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)      'Empresa
                    SQL = SQL + MSqlStr(MFormat(MVal(PSqlMaxReg("ContLancamentoVinculoTmp", "Sequencia")) + 1, "#####")) + ", " + Chr(13) 'Sequencia
                    SQL = SQL + MSqlStr("00") + ", " + Chr(13)                       'Tipo
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                         'RefReg
                    SQL = SQL + MSqlNum(VrEmpCC(A)) + ", " + Chr(13)                 'Valor
                    SQL = SQL + MSqlNum(VrEmpCC(A)) + ", " + Chr(13)                 'ValorDoc
                    SQL = SQL + MSqlStr(MFormat(A, "##")) + ", " + Chr(13)           'EmprReg
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                         'Documento
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                         'RefCod
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                         'RefNom
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                         'RefCpf
                    SQL = SQL + MSqlStr("AJUSTE BASE C.CUSTO") + ", " + Chr(13)      'RefAux
                    SQL = SQL + MSqlStr("") + ") " + Chr(13)                         'RefTipo
                    AbreTabela.SqlSELECT (SQL)
                    '****************************************************************************************************************
                End If
                If VrEmpCC(A) <> 0 And VrEmpVinc(A) <> 0 Then
                    Per = VrEmpCC(A) / VrEmpVinc(A)
                    '****************************************************************************************************************
                    SQL = " UPDATE ContLancamentoVinculoTmp SET "
                    SQL = SQL + " Valor = Valor * " + MSqlNum(Per) + ","
                    SQL = SQL + " ValorDoc = ValorDoc * " + MSqlNum(Per)
                    SQL = SQL + " WHERE EmprReg = " + MSqlStr(MFormat(A, "##"))
                    AbreTabela.SqlSELECT (SQL)
                    '****************************************************************************************************************
                End If
            End If
        Next A
        '****************************************************************************************************************************
        Screen.MousePointer = 0
        '****************************************************************************************************************************
        DisplayVinculo
        '****************************************************************************************************************************
    End If
    If Index = 1 Then
        '****************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '****************************************************************************************************************************
        SQL = " DELETE ContLancamentoCCustoTmp" + Chr(13)
        SQL = SQL + " WHERE CCusto IN (SELECT Codigo" + Chr(13)
        SQL = SQL + "                  FROM CadCCusto" + Chr(13)
        SQL = SQL + "                  WHERE SUBSTR(Referencia,1,3) NOT IN (SELECT EmprReg||'.' FROM ContLancamentoVinculoTmp)" + Chr(13)
        SQL = SQL + "                 )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "UPDATE ContLancamentoCCustoTmp SET Valor = ABS(ROUND(Valor,2))"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************
        Screen.MousePointer = 0
        '****************************************************************************************************************************
        DisplayCCusto
    End If
End Sub
Private Sub AjustaCCusto_Vinculo()
        If MNull(TxtRegistro) = "" Then Exit Sub
        '****************************************************************************************************************
        SQL = "DELETE ContLancamentoCCustoTmp"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************
        Sequencia = 0
        '****************************************************************************************************************
        If MVal(MRight(LblCCDeb, ":")) <> 0 Then
            '************************************************************************************************************
            Sequencia = Sequencia + 1
            '************************************************************************************************************
            SQL = "INSERT INTO ContLancamentoCCustoTmp (" + Chr(13)
            SQL = SQL + "Registro" + ", " + Chr(13)
            SQL = SQL + "Empresa" + ", " + Chr(13)
            SQL = SQL + "Sequencia" + ", " + Chr(13)
            SQL = SQL + "CCusto" + ", " + Chr(13)
            SQL = SQL + "Valor" + ", " + Chr(13)
            SQL = SQL + "DC" + ") " + Chr(13)
            SQL = SQL + "VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
            SQL = SQL + MSqlStr(PFormat(Sequencia, "#####")) + ", " + Chr(13)
            SQL = SQL + MSqlStr(PFormat(TxtOrigem, "#####")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(MVal(MRight(LblCCDeb, ":"))) + ", " + Chr(13)
            SQL = SQL + MSqlStr("D") + ") " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
        '****************************************************************************************************************
        If MVal(MRight(LblCCCre, ":")) <> 0 Then
            '************************************************************************************************************
            Sequencia = Sequencia + 1
            '************************************************************************************************************
            SQL = "INSERT INTO ContLancamentoCCustoTmp (" + Chr(13)
            SQL = SQL + "Registro" + ", " + Chr(13)
            SQL = SQL + "Empresa" + ", " + Chr(13)
            SQL = SQL + "Sequencia" + ", " + Chr(13)
            SQL = SQL + "CCusto" + ", " + Chr(13)
            SQL = SQL + "Valor" + ", " + Chr(13)
            SQL = SQL + "DC" + ") " + Chr(13)
            SQL = SQL + "VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
            SQL = SQL + MSqlStr(PFormat(Sequencia, "#####")) + ", " + Chr(13)
            SQL = SQL + MSqlStr(PFormat(TxtOrigem, "#####")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(MVal(MRight(LblCCCre, ":"))) + ", " + Chr(13)
            SQL = SQL + MSqlStr("C") + ") " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
        '****************************************************************************************************************
        DisplayCCusto
        '****************************************************************************************************************
        SQL = "DELETE ContLancamentoVinculoTmp"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************
        Sequencia = 0
        '****************************************************************************************************************
        Sequencia = Sequencia + 1
        '****************************************************************************************************************
        SQL = "INSERT INTO ContLancamentoVinculoTmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "Tipo" + ", " + Chr(13)
        SQL = SQL + "RefReg" + ", " + Chr(13)
        SQL = SQL + "Valor" + ", " + Chr(13)
        SQL = SQL + "ValorDoc" + ", " + Chr(13)
        SQL = SQL + "EmprReg" + ", " + Chr(13)
        SQL = SQL + "Documento" + ", " + Chr(13)
        SQL = SQL + "RefCod" + ", " + Chr(13)
        SQL = SQL + "RefNom" + ", " + Chr(13)
        SQL = SQL + "RefCpf" + ", " + Chr(13)
        SQL = SQL + "RefAux" + ", " + Chr(13)
        SQL = SQL + "RefTipo" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)                'Registro
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)      'Empresa
        SQL = SQL + MSqlStr(PFormat(Sequencia, "#####")) + ", " + Chr(13) 'Sequencia
        SQL = SQL + MSqlStr("00") + ", " + Chr(13)                       'Tipo
        SQL = SQL + MSqlStr("") + ", " + Chr(13)                         'RefReg
        SQL = SQL + MSqlNum(MVal(MRight(TxtValor, ":"))) + ", " + Chr(13)                'Valor
        SQL = SQL + MSqlNum(MVal(MRight(TxtValor, ":"))) + ", " + Chr(13)                'ValorDoc
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)      'EmprReg
        SQL = SQL + MSqlStr("") + ", " + Chr(13)                         'Documento
        SQL = SQL + MSqlStr("") + ", " + Chr(13)                         'RefCod
        SQL = SQL + MSqlStr("") + ", " + Chr(13)                         'RefNom
        SQL = SQL + MSqlStr("") + ", " + Chr(13)                         'RefCpf
        SQL = SQL + MSqlStr("") + ", " + Chr(13)                         'RefAux
        SQL = SQL + MSqlStr("") + ") " + Chr(13)                         'RefTipo
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************
        DisplayVinculo
        '****************************************************************************************************************
        DisplayTotVinc
        '****************************************************************************************************************
End Sub
Private Sub Limpa_Campos()
    FraConsulta.Visible = False
    ChecadoOk = False
    '****************************************************************************************************************************
    If Opcao <> "C" Then TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    TxtRegistro = ""
    TxtData = ""
    TxtLote = ""
    TxtOrigem = ""
    TxtDebite = ""
    TxtTipoMovimento = ""
    TxtSigla = ""
    TxtCredite = ""
    TxtHistoricoCodigo = ""
    TxtHistorico = ""
    TxtValor = ""
    TxtEfetivado = ""
    TxtVinculado = ""
    TxtRateio = ""
    CmdLctoLote.Visible = False
    '****************************************************************************************************************************
    LblDebiteDescricao.Caption = ""
    LblTipoMovimentoDescricao.Caption = ""
    LblSiglaDescricao.Caption = ""
    LblCrediteDescricao.Caption = ""
    LblDados.Caption = ""
    LblTotal.Caption = ""
    LblVinculo.Caption = ""
    LblCCDeb.Caption = ""
    LblCCCre.Caption = ""
    '****************************************************************************************************************************
    LblCCCrediteDescricao.Caption = ""
    LblCCDebiteDescricao.Caption = ""
    TxtCCDebite = ""
    TxtCCCredite = ""
    '****************************************************************************************************************************
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
    '********************************************* CCUSTO ***********************************************************************
    ScrollCCusto = 0
    For A = 0 To 4
        TxtGridCCusto(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE ContLancamentoCCustoTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridContLancamentoCCusto.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridContLancamentoCCusto.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridCCusto.DataSource = TblGridContLancamentoCCusto
    '********************************************* VINCULO **********************************************************************
    ScrollVinculo = 0
    For A = 0 To 12
        TxtGridVinculo(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE ContLancamentoVinculoTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridContLancamentoVinculo.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridContLancamentoVinculo.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridVinculo.DataSource = TblGridContLancamentoVinculo
    '********************************************* LOTE *************************************************************************
    ScrollLote = 0
    For A = 0 To 7
        TxtGridLote(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE ContLancamentoLoteTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridContLancamentoLote.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridContLancamentoLote.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridLote.DataSource = TblGridContLancamentoLote
    '****************************************************************************************************************************
    FraLctoLote.Visible = False
End Sub
Private Sub Botao_Gravar()
    If Not (Opcao = "I" Or Opcao = "A") Then GoTo 1000
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM ContLancamentoVinculoTmp WHERE Valor < 0"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) > 0 Then
      Me.Hide
      MsgBox "VERIFIQUE LANÇAMENTOS IMCOMPATIVEIS NOS VÍNCULOS (VALOR(ES) NEGATIVO)", vbExclamation, "Atenção"
      Me.Show: DoEvents
      TabNavegacao.Tab = 1
      CmdVinculo(0).SetFocus
      Exit Sub
    End If
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM ContLancamentoCCustoTmp WHERE Valor < 0"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) > 0 Then
      Me.Hide
      MsgBox "VERIFIQUE LANÇAMENTOS IMCOMPATIVEIS NOS C.CUSTOS(VALOR(ES) NEGATIVO)", vbExclamation, "Atenção"
      Me.Show: DoEvents
      TabNavegacao.Tab = 2
      CmdCCusto(0).SetFocus
      Exit Sub
    End If
    '****************************************************************************************************************************
    Dim Total As Double
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    If TxtRegistro = "" Then TxtRegistro.SetFocus: Exit Sub
    If TxtData = "" Then TxtData.SetFocus: Exit Sub
    If TxtLote = "" Then TxtLote.SetFocus: Exit Sub
    If TxtHistoricoCodigo <> "0001" Then
        If TxtDebite = "" Then TxtDebite.SetFocus: Exit Sub
        If TxtCredite = "" Then TxtCredite.SetFocus: Exit Sub
    End If
    If TxtOrigem = "" Then TxtOrigem.SetFocus: Exit Sub
    '****************************************************************************************************************************
    If TxtDebite = "" Then TxtDebite = "00000-0"
    If TxtCredite = "" Then TxtCredite = "00000-0"
    '****************************************************************************************************************************
    If TxtTipoMovimento = "" Then TxtTipoMovimento = "000"
    If TxtSigla = "" Then TxtSigla = "000"
    '****************************************************************************************************************************
    If TxtHistorico <> "" And TxtHistoricoCodigo = "" Then TxtHistoricoCodigo = "0000"
    If TxtHistoricoCodigo = "" Then TxtHistoricoCodigo.SetFocus: Exit Sub
    If TxtHistorico = "" Then TxtHistorico.SetFocus: Exit Sub
    If TxtValor = "" Then TxtValor.SetFocus: Exit Sub
    If MVal(TxtValor) = 0 Then TxtValor.SetFocus: Exit Sub
    'If TxtEfetivado = "" Then TxtEfetivado.SetFocus: Exit Sub
    '****************************************************************************************************************************
    If TxtDebite = "00000-0" And MVal(MRight(LblCCDeb, ":")) = 0 And MVal(MRight(LblCCCre, ":")) = MVal(MRight(LblTotal, ":")) Then GoTo 1000
    If TxtCredite = "00000-0" And MVal(MRight(LblCCCre, ":")) = 0 And MVal(MRight(LblCCDeb, ":")) = MVal(MRight(LblTotal, ":")) Then GoTo 1000
    If MVal(MRight(LblCCDeb, ":")) <> MVal(MRight(LblTotal, ":")) Or MVal(MRight(LblCCCre, ":")) <> MVal(MRight(LblTotal, ":")) Then
        Exit Sub
    End If
    '****************************************************************************************************************************
1000
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    FraCCPadrao.Visible = False
    ChkLimpar.Visible = False
    ChkLimpar.Value = 1
    CmdLctoLote.Visible = False
    If Button.Key = "CmdIncluir" Then
        BloqueioOk = False
        BloqueioContabil
        If BloqueioOk = True Then Exit Sub
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRegistro.SetFocus
        ChkLimpar.Visible = True
        AjusteAutomatico = True
    End If
    If Button.Key = "CmdExcluir" Then
        BloqueioOk = False
        BloqueioContabil
        If BloqueioOk = True Then Exit Sub
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRegistro.SetFocus
        FraRegNavega.Visible = True
        CmdPosMinMax
        AjusteAutomatico = True
    End If
    If Button.Key = "CmdAlterar" Then
        BloqueioOk = False
        BloqueioContabil
        If BloqueioOk = True Then Exit Sub
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRegistro.SetFocus
        FraRegNavega.Visible = True
        CmdPosMinMax
        AjusteAutomatico = True
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRegistro.SetFocus
        FraRegNavega.Visible = True
        CmdPosMinMax
    End If
    If Button.Key = "CmdConsultar" Then
        Opcao = "C"
        Desativa_Botao
        Gravar.Visible = False
        Primeiro.Visible = True
        Anterior.Visible = True
        Proximo.Visible = True
        Ultimo.Visible = True
        OptRegistro.Visible = True
        OptData.Visible = True
        OptLote.Visible = True
        Navega.Visible = True
        OptRegistro.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Me.Show
        FrmContLancamentoRel.Show
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridContLancamento.Show
    End If
    If Button.Key = "CmdExcel" Then
        Importar
        Exit Sub
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub PosicionarGrid()
    '********************************************* CCUSTO ***********************************************************************
    PosL = 400
    ScrollCCusto.Min = 0
    ScrollCCusto.Value = 0
    ScrollCCusto.Max = 0
    For A = 0 To 5
        TxtGridCCusto(A).Alignment = DBGridCCusto.Columns(A).Alignment
        TxtGridCCusto(A).Top = 0
        TxtGridCCusto(A).Left = PosL
        TxtGridCCusto(A).Width = DBGridCCusto.Columns(A).Width
        ScrollCCusto.Max = ScrollCCusto.Max + DBGridCCusto.Columns(A).Width
        PosL = PosL + DBGridCCusto.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraCCustoPrincipal.Caption = ""
    FraCCusto.Caption = ""
    FraCCustoBase.Caption = ""
    FraCCustoNavega.Caption = ""
    FraCCustoDados.Caption = ""
    FraCCustoBase.BorderStyle = 0
    FraCCustoNavega.BorderStyle = 0
    FraCCustoDados.BorderStyle = 0
    FraCCustoBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridCCusto.Left = 100
    DBGridCCusto.Top = 50
    DBGridCCusto.Height = 1500
    DBGridCCusto.Width = PosL
    '****************************************************************************************************************************
    FraCCusto.Left = 100
    FraCCusto.Top = 150
    FraCCusto.Height = 2800
    FraCCusto.Width = 10300
    '****************************************************************************************************************************
    FraCCustoBase.Left = 700
    FraCCustoBase.Top = 120
    FraCCustoBase.Height = 2100
    FraCCustoBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraCCustoNavega.Left = 0
    FraCCustoNavega.Top = 0
    FraCCustoNavega.Height = 1550
    FraCCustoNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraCCustoDados.Left = 0
    FraCCustoDados.Top = 1600
    FraCCustoDados.Height = 500
    FraCCustoDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraCCustoBotao.Left = 1000
    FraCCustoBotao.Top = 2300
    FraCCustoBotao.Height = 400
    FraCCustoBotao.Width = 1300
    '****************************************************************************************************************************
    CmdCCustoFirst.Left = 100
    CmdCCustoFirst.Top = 500
    CmdCCustoFirst.Height = 300
    CmdCCustoFirst.Width = 300
    '****************************************************************************************************************************
    CmdCCustoPrevious.Left = 100
    CmdCCustoPrevious.Top = 800
    CmdCCustoPrevious.Height = 300
    CmdCCustoPrevious.Width = 300
    '****************************************************************************************************************************
    CmdCCustoNext.Left = 100
    CmdCCustoNext.Top = 1100
    CmdCCustoNext.Height = 300
    CmdCCustoNext.Width = 300
    '****************************************************************************************************************************
    CmdCCustoLast.Left = 100
    CmdCCustoLast.Top = 1400
    CmdCCustoLast.Height = 300
    CmdCCustoLast.Width = 300
    '****************************************************************************************************************************
    CmdCCustoScroll.Left = 500
    '********************************************* VINCULO **********************************************************************
    PosL = 400
    ScrollVinculo.Min = 0
    ScrollVinculo.Value = 0
    ScrollVinculo.Max = 0
    For A = 0 To 12
        TxtGridVinculo(A).Alignment = DBGridVinculo.Columns(A).Alignment
        TxtGridVinculo(A).Top = 0
        TxtGridVinculo(A).Left = PosL
        TxtGridVinculo(A).Width = DBGridVinculo.Columns(A).Width
        ScrollVinculo.Max = ScrollVinculo.Max + DBGridVinculo.Columns(A).Width
        PosL = PosL + DBGridVinculo.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraVinculoPrincipal.Caption = ""
    FraVinculo.Caption = ""
    FraVinculoBase.Caption = ""
    FraVinculoNavega.Caption = ""
    FraVinculoDados.Caption = ""
    FraVinculoBase.BorderStyle = 0
    FraVinculoNavega.BorderStyle = 0
    FraVinculoDados.BorderStyle = 0
    FraVinculoBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridVinculo.Left = 100
    DBGridVinculo.Top = 50
    DBGridVinculo.Height = 1500
    DBGridVinculo.Width = PosL
    '****************************************************************************************************************************
    FraVinculo.Left = 100
    FraVinculo.Top = 150
    FraVinculo.Height = 2800
    FraVinculo.Width = 10300
    '****************************************************************************************************************************
    FraVinculoBase.Left = 700
    FraVinculoBase.Top = 120
    FraVinculoBase.Height = 2100
    FraVinculoBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraVinculoNavega.Left = 0
    FraVinculoNavega.Top = 0
    FraVinculoNavega.Height = 1550
    FraVinculoNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraVinculoDados.Left = 0
    FraVinculoDados.Top = 1600
    FraVinculoDados.Height = 500
    FraVinculoDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraVinculoBotao.Left = 1000
    FraVinculoBotao.Top = 2300
    FraVinculoBotao.Height = 400
    FraVinculoBotao.Width = 1300
    '****************************************************************************************************************************
    CmdVinculoFirst.Left = 100
    CmdVinculoFirst.Top = 500
    CmdVinculoFirst.Height = 300
    CmdVinculoFirst.Width = 300
    '****************************************************************************************************************************
    CmdVinculoPrevious.Left = 100
    CmdVinculoPrevious.Top = 800
    CmdVinculoPrevious.Height = 300
    CmdVinculoPrevious.Width = 300
    '****************************************************************************************************************************
    CmdVinculoNext.Left = 100
    CmdVinculoNext.Top = 1100
    CmdVinculoNext.Height = 300
    CmdVinculoNext.Width = 300
    '****************************************************************************************************************************
    CmdVinculoLast.Left = 100
    CmdVinculoLast.Top = 1400
    CmdVinculoLast.Height = 300
    CmdVinculoLast.Width = 300
    '****************************************************************************************************************************
    CmdVinculoScroll.Left = 500
    '********************************************* LOTE *************************************************************************
    PosL = 400
    ScrollLote.Min = 0
    ScrollLote.Value = 0
    ScrollLote.Max = 0
    For A = 0 To 7
        TxtGridLote(A).Alignment = DBGridLote.Columns(A).Alignment
        TxtGridLote(A).Top = 0
        TxtGridLote(A).Left = PosL
        TxtGridLote(A).Width = DBGridLote.Columns(A).Width
        ScrollLote.Max = ScrollLote.Max + DBGridLote.Columns(A).Width
        PosL = PosL + DBGridLote.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraLotePrincipal.Caption = ""
    FraLote.Caption = ""
    FraLoteBase.Caption = ""
    FraLoteNavega.Caption = ""
    FraLoteDados.Caption = ""
    FraLoteBase.BorderStyle = 0
    FraLoteNavega.BorderStyle = 0
    FraLoteDados.BorderStyle = 0
    FraLoteBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridLote.Left = 100
    DBGridLote.Top = 50
    DBGridLote.Height = 1500
    DBGridLote.Width = PosL
    '****************************************************************************************************************************
    FraLote.Left = 100
    FraLote.Top = 150
    FraLote.Height = 2800
    FraLote.Width = 10300
    '****************************************************************************************************************************
    FraLoteBase.Left = 700
    FraLoteBase.Top = 120
    FraLoteBase.Height = 2100
    FraLoteBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraLoteNavega.Left = 0
    FraLoteNavega.Top = 0
    FraLoteNavega.Height = 1550
    FraLoteNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraLoteDados.Left = 0
    FraLoteDados.Top = 1600
    FraLoteDados.Height = 500
    FraLoteDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraLoteBotao.Left = 1000
    FraLoteBotao.Top = 2300
    FraLoteBotao.Height = 400
    FraLoteBotao.Width = 1300
    '****************************************************************************************************************************
    CmdLoteFirst.Left = 100
    CmdLoteFirst.Top = 500
    CmdLoteFirst.Height = 300
    CmdLoteFirst.Width = 300
    '****************************************************************************************************************************
    CmdLotePrevious.Left = 100
    CmdLotePrevious.Top = 800
    CmdLotePrevious.Height = 300
    CmdLotePrevious.Width = 300
    '****************************************************************************************************************************
    CmdLoteNext.Left = 100
    CmdLoteNext.Top = 1100
    CmdLoteNext.Height = 300
    CmdLoteNext.Width = 300
    '****************************************************************************************************************************
    CmdLoteLast.Left = 100
    CmdLoteLast.Top = 1400
    CmdLoteLast.Height = 300
    CmdLoteLast.Width = 300
    '****************************************************************************************************************************
    CmdLoteScroll.Left = 500
    '****************************************************************************************************************************
End Sub
Private Sub ScrollCCusto_Change()
    '********************************************* CCUSTO ***********************************************************************
    FraCCustoNavega.Left = -ScrollCCusto.Value
    FraCCustoDados.Left = -ScrollCCusto.Value
End Sub
Private Sub ScrollLote_Change()
    '********************************************* LOTE *************************************************************************
    FraLoteNavega.Left = -ScrollLote.Value
    FraLoteDados.Left = -ScrollLote.Value
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    If FraConsulta.Visible = True Then CmdCancel_Click
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 0 And FraLctoLote.Visible = True Then
        If Opcao = "I" Or Opcao = "A" Then
           CmdLote_Click (0)
        Else
           CmdLote(0).SetFocus
        End If
    End If
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 1 Then
        FraConsulta.Visible = False
        If TxtVinculado >= "1" And TxtVinculado <= "7" Then
            CmdVinculo(0).Visible = False
            CmdVinculo(1).Visible = False
        Else
            CmdVinculo(0).Visible = True
            CmdVinculo(1).Visible = True
        End If
        If Opcao = "I" Or Opcao = "A" Then
            FraVinculoDados.Enabled = True
            CmdVinculo(0).Visible = True
            CmdVinculo(1).Visible = True
        Else
            FraVinculoDados.Enabled = False
            CmdVinculo(0).Visible = False
            CmdVinculo(1).Visible = False
        End If
    End If
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 2 Then
        If TxtVinculado >= "1" And TxtVinculado <= "7" Then
            CmdCCusto(0).Visible = False
            CmdCCusto(1).Visible = False
        Else
            CmdCCusto(0).Visible = True
            CmdCCusto(1).Visible = True
        End If
        If Opcao = "I" Or Opcao = "A" Then
            FraCCustoDados.Enabled = True
            CmdCCusto(0).Visible = True
            CmdCCusto(1).Visible = True
        Else
            FraCCustoDados.Enabled = False
            CmdCCusto(0).Visible = False
            CmdCCusto(1).Visible = False
        End If
    End If
End Sub
Private Sub ScrollVinculo_Change()
    '********************************************* VINCULO **********************************************************************
    FraVinculoNavega.Left = -ScrollVinculo.Value
    FraVinculoDados.Left = -ScrollVinculo.Value
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 200
    End If
    If Opcao = "I" And FraLctoLote.Visible = True Then
        FraLctoLote.Visible = False
        '****************************************************************************************************************************
        SQL = "SELECT MAX(Sequencia) FROM ContLancamentoLoteTmp" + Chr(13)
        Set TblConsLote = AbreTabela.SqlSELECT(SQL)
        MaxSeq = TblConsLote(0)
        Set TblConsLote = Nothing
        '****************************************************************************************************************************
        SQL = "SELECT * FROM ContLancamentoLoteTmp" + Chr(13)
        SQL = SQL + " ORDER BY Sequencia"
        Set TblConsLote = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsLote.EOF) Then
            TblConsLote.MoveFirst
            While Not (TblConsLote.EOF)
                Sequencia = TblConsLote("Sequencia")
                TxtTipoMovimento = TblConsLote("TipoMovimento")
                If TblConsLote("DC") = "D" Then
                   TxtDebite = TblConsLote("Conta")
                   TxtCredite = "00000-0"
                Else
                   TxtDebite = "00000-0"
                   TxtCredite = TblConsLote("Conta")
                End If
                TxtHistoricoCodigo = MNull(TblConsLote("HistoricoCodigo"))
                TxtHistorico = TblConsLote("Historico")
                TxtValor = TblConsLote("Valor")
                '********************************************************************************************************************
                MudouValorBase = True
                DisplaySaldo
                DescricaoDados
                DisplayTotLcto
               '********************************************************************************************************************
               TabNavegacao.Tab = 0
               TabNavegacao.Tab = 1
               TabNavegacao.Tab = 2
                Gravar_Tabela
                '********************************************* CCUSTO ***************************************************************
                ScrollCCusto = 0
                For A = 0 To 4
                    TxtGridCCusto(A) = ""
                Next A
                '********************************************************************************************************************
                On Error Resume Next
                SQL = "DELETE ContLancamentoCCustoTmp"
                AbreTabela.SqlSELECT (SQL)
                On Error GoTo 0
                '********************************************************************************************************************
                On Error Resume Next
                TblGridContLancamentoCCusto.Close
                On Error GoTo 0
                If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
                TblGridContLancamentoCCusto.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
                Set DBGridCCusto.DataSource = TblGridContLancamentoCCusto
                '******************************************** VINCULO ***************************************************************
                ScrollVinculo = 0
                For A = 0 To 12
                    TxtGridVinculo(A) = ""
                Next A
                '********************************************************************************************************************
                On Error Resume Next
                SQL = "DELETE ContLancamentoVinculoTmp"
                AbreTabela.SqlSELECT (SQL)
                On Error GoTo 0
                '********************************************************************************************************************
                On Error Resume Next
                TblGridContLancamentoVinculo.Close
                On Error GoTo 0
                If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
                TblGridContLancamentoVinculo.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
                Set DBGridVinculo.DataSource = TblGridContLancamentoVinculo
                '********************************************************************************************************************
                If Sequencia < MaxSeq Then
                    TxtRegistro = PSqlRegSeq("ContLancamento", TblWorkEmp("Empresa"), True)
                End If
                '********************************************************************************************************************
                TblConsLote.MoveNext
            Wend
        End If
        Set TblConsLote = Nothing
        Limpa_Campos
        GoTo 100
    End If
    Gravar_Tabela
    If ChkLimpar.Value = 1 Then
       Limpa_Campos
    End If
100
    LblTotal.Caption = ""
    LblVinculo.Caption = ""
    LblCCDeb.Caption = ""
    LblCCCre.Caption = ""
 
200
    Gravar.Enabled = False
    TxtRegistro.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    On Error GoTo 10
    TblContLancamento.MoveFirst
    Ler_Tabela
    Navega.Value = 0
10
End Sub
Private Sub Primeiro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Anterior_Click()
    If TblContLancamento.BOF Then Exit Sub
    TblContLancamento.MovePrevious
    If TblContLancamento.BOF Then Exit Sub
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
    If TblContLancamento.EOF Then Exit Sub
    TblContLancamento.MoveNext
    If TblContLancamento.EOF Then Exit Sub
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
Private Sub TxtOrigem_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtOrigem.SelStart = 0
    TxtOrigem.SelLength = Len(TxtOrigem)
    TxtOrigem.BackColor = &H80000016
End Sub
Private Sub TxtOrigem_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtOrigem = ""
        FocoPoint = True
        Set Foco = Me.TxtOrigem
        FrmGridCadEmpresa.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOrigem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOrigem_LostFocus()
    TxtOrigem.BackColor = &H80000005
    If Len(TxtOrigem) <> 0 Then
        MascTip = "##": MascCpo = TxtOrigem: Mascara: TxtOrigem = MascRet
        If TxtOrigem = "00" Or Trim(TxtOrigem) = "" Then
            MsgBox "Obrigatório informar empresa de origem", vbExclamation, "Atenção"
            TxtOrigem.SetFocus
            Exit Sub
        End If
          
        SQL = "SELECT * FROM CadEmpresa" + Chr(13)
        SQL = SQL + " WHERE Codigo =" + MSqlStr(TxtOrigem) + Chr(13)
        SQL = SQL + " AND   Codigo IN (SELECT Associacao FROM CadEmpresaGrupo WHERE Sistema = " + MSqlStr(UCase("Contabilidade")) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
        SQL = SQL + " ORDER BY Codigo"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If (TblCons.EOF) Then
            MsgBox "Empesa Origem Informada não Vinculada a empresa Global" + " " + PFormat(TblWorkEmp("Empresa"), "##") + ". Verifique!", vbCritical, "Atenção"
            TxtOrigem.SetFocus
            Exit Sub
        End If
        Set TblCons = Nothing
        '---------------------------------------------------------------------------------------------------------
        SQL = "UPDATE ContLancamentoCCustoTmp SET" + Chr(13)
        SQL = SQL + " CCusto = " + MSqlStr("000" + TxtOrigem) + Chr(13)
        SQL = SQL + " WHERE CCusto <> " + MSqlStr("00000")
        AbreTabela.SqlSELECT (SQL)
        '---------------------------------------------------------------------------------------------------------
        DisplayCCusto
        '---------------------------------------------------------------------------------------------------------
    End If
End Sub
Private Sub Ultimo_Click()
    On Error GoTo 10
    TblContLancamento.MoveLast
    Ler_Tabela
    Navega.Value = Navega.Max
10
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
    Navega.SelStart = TblContLancamento.AbsolutePosition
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
    On Error GoTo 10
    TblContLancamento.MoveFirst
    TblContLancamento.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
10
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM ContLancamento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data")))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM ContLancamento "
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data")))
    '****************************************************************************************************************************
    SQL = SQL + " ORDER BY Registro"
    Set TblContLancamento = AbreTabela.SqlSELECT(SQL)
    TblContLancamento.MoveFirst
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
Private Sub OptData_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = "SELECT COUNT(*) FROM ContLancamento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data")))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM ContLancamento "
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data")))
    '****************************************************************************************************************************
    SQL = SQL + " ORDER BY Data"
    Set TblContLancamento = AbreTabela.SqlSELECT(SQL)
    TblContLancamento.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptData_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptLote_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM ContLancamento"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data")))
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM ContLancamento "
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data")))
    SQL = SQL + " ORDER BY Lote"
    Set TblContLancamento = AbreTabela.SqlSELECT(SQL)
    TblContLancamento.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptLote_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtRegistro_GotFocus()
    If MVal(TxtRegistro) = 0 Then TxtRegistro = ""
    If F1 = True Then
        F1 = False
        Exit Sub
    End If
    If Opcao = "I" Then
         TxtRegistro = PSqlRegSeq("ContLancamento", TblWorkEmp("Empresa"), True)
    Else
        If Opcao = "A" Or Opcao = "E" Or Opcao = "V" Then
            If TxtRegistro = "" Then
                SQL = "SELECT MAX(Registro) FROM ContLancamento "
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
                SQL = SQL + " AND   Data BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data")))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                TxtRegistro = MFormat(TblCons(0), "##########")
                Set TblCons = Nothing
            End If
        End If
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
        Set Foco = Me.TxtRegistro
        F1 = True
        FrmGridContLancamento.Show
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
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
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
    If FocoPoint = True Then Exit Sub
    If TxtRegistro = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
    DescricaoDados
    SQL = "SELECT Registro , Data , Efetivado , Vinculado FROM ContLancamento WHERE Registro = " + MSqlStr(TxtRegistro)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   'SQL = SQL + " AND   Data BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data")))
    Set TblContLancamento = AbreTabela.SqlSELECT(SQL)
    If Not (TblContLancamento.EOF) Then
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
            DoEvents
            Exit Sub
        End If
        If TblContLancamento("Efetivado") = "X" Then
            Ler_Tabela
            Me.Hide
            MsgBox "Já Efetivado !!! Não pode ser modificado ... ", vbExclamation, "Atenção"
            Me.Show: DoEvents
            TxtRegistro.SetFocus
            Exit Sub
        End If
        If Opcao = "A" And TblContLancamento("Vinculado") = "8" Then
               'Ler_Tabela
               'MsgBox "NÃO PODE SER ALTERADO ! ! !" + Chr(13) + Chr(13) + "Elimine o Lote e Reprocesse no Superus.", vbExclamation, "Atenção"
               'Limpa_Campos
               'TxtRegistro.SetFocus
               'Exit Sub
        End If
        If Opcao = "I" Or Opcao = "A" Or Opcao = "E" Then
            If Right(Format(TblContLancamento("Data"), "MM/YYYY"), 7) <> Right(Format(TblWorkEmp("Data"), "MM/YYYY"), 7) Then
                Ler_Tabela
                MsgBox "Não Pertence ao Mes de Referência ! ! !", vbExclamation, "Atenção"
'                Limpa_Campos
'                TxtRegistro.SetFocus
'                Exit Sub
            End If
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
Private Sub CmdPos_GotFocus(Index As Integer)
    TxtRegistro = ""
    Limpa_Campos
End Sub
Private Sub CmdPosMinMax()
    SQL = "SELECT Registro FROM ContLancamento "
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data")))
    SQL = SQL + " ORDER BY Registro"
    Set TblContLancamentoNavega = AbreTabela.SqlSELECT(SQL)
End Sub
Private Sub CmdPos_KeyPress(Index As Integer, KeyAscii As Integer)
   If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub CmdPos_Click(Index As Integer)
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    On Error GoTo 1000
    If TxtRegistro = "" Then
       TxtRegistro = Registro
    End If
    If TxtRegistro <> "" Then
        If TblContLancamentoNavega.EOF Or TblContLancamentoNavega.BOF Then
            TblContLancamentoNavega.MoveFirst
        End If
        If TblContLancamentoNavega("Registro") <> TxtRegistro Then
            TblContLancamentoNavega.MoveFirst
            While Not (TblContLancamentoNavega("Registro") = TxtRegistro)
                TblContLancamentoNavega.MoveNext
            Wend
        End If
        Reg = TxtRegistro
    End If
    If Index = 0 Then
        TblContLancamentoNavega.MoveFirst
        Reg = TblContLancamentoNavega("Registro")
    End If
    If Index = 1 Then
        TblContLancamentoNavega.MovePrevious
        Reg = TblContLancamentoNavega("Registro")
    End If
    If Index = 2 Then
        TblContLancamentoNavega.MoveNext
        Reg = TblContLancamentoNavega("Registro")
    End If
    If Index = 3 Then
        TblContLancamentoNavega.MoveLast
        Reg = TblContLancamentoNavega("Registro")
    End If
    If Reg = "" Then Exit Sub
    TxtRegistro = Reg
1000
    DescricaoDados
    SQL = "SELECT Registro , Data , Efetivado , Vinculado FROM ContLancamento WHERE Registro = " + MSqlStr(TxtRegistro)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data")))
    Set TblContLancamento = AbreTabela.SqlSELECT(SQL)
    Ler_Tabela
    ClickNavega = False
    TxtRegistro.SetFocus
    Screen.MousePointer = 0
    Exit Sub
End Sub
Private Sub CmdPos_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    ClickNavega = True
End Sub
Private Sub FraRegNavegaBase_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    ClickNavega = False
End Sub
Private Sub FraRegNavega_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    ClickNavega = True
End Sub
Private Sub TxtData_GotFocus()
    If Not (Opcao = "I" Or Opcao = "A") Then Exit Sub
    If Opcao = "I" Or (TxtData = "" Or Val(TxtData) = 0) Then
        If TxtRegistro <> "" Then TxtData = CStr(TblWorkEmp("Data"))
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
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
    If Len(TxtData) <> 0 Then
        Set Foco = Me.TxtData
        MascTip = "##/##/####": MascCpo = TxtData: Mascara: TxtData = MascRet
        If Opcao = "I" Or Opcao = "A" Then
            If Right(TxtData, 7) <> Format(TblWorkEmp("Data"), "MM/YYYY") Then
                MsgBox "Data diferente do Mês/Ano Selecionado", vbExclamation, "Atenção"
                TxtLote.SelStart = 0
                TxtLote.SelLength = Len(TxtLote)
                TxtLote.BackColor = &H80000016
            End If
        End If
        DescricaoDados
    End If
End Sub
Private Sub CmdProximoLote_Click()
    If Opcao = "I" Then
        SQL = " SELECT Registro AS Lote " + Chr(13)
        SQL = SQL + " FROM ( " + Chr(13)
        SQL = SQL + "       SELECT Registro FROM RegistroPadrao" + Chr(13)
        SQL = SQL + "       WHERE  Registro " + MSqlStrBt("000001", "999999") + Chr(13)
        SQL = SQL + "       MINUS" + Chr(13)
        SQL = SQL + "       SELECT Lote" + Chr(13)
        SQL = SQL + "       FROM ContLancamento" + Chr(13)
        SQL = SQL + "       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "       AND Data BETWEEN " + MSqlDat(MDataPri(TxtData)) + " AND " + MSqlDat(MDataUlt(TxtData)) + Chr(13)
        SQL = SQL + "       ) A" + Chr(13)
        SQL = SQL + " WHERE ROWNUM = 1" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtLote = TblCons("Lote")
        Set TblCons = Nothing
        '****************************************************************************************************************************
    End If
    TxtOrigem.SetFocus
End Sub
Private Sub TxtLote_GotFocus()
    TxtLote.SelStart = 0
    TxtLote.SelLength = Len(TxtLote)
    TxtLote.BackColor = &H80000016
End Sub
Private Sub TxtLote_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLote_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLote_LostFocus()
    TxtLote.BackColor = &H80000005
    If Len(TxtLote) <> 0 Then
        MascTip = "######": MascCpo = TxtLote: Mascara: TxtLote = MascRet
        If TxtLote = "999999" Then
            MsgBox "Lote reservado para apuração de resultado do exercício", vbExclamation, "Atenção"
        End If
        If Val(TxtVinculado) <> MVal(Left(TxtLote, 1)) Then
            MsgBox "O Lote necessariamente tem que começar por : (" + CStr(Val(TxtVinculado)) + ")", vbExclamation, "Atenção"
            TxtLote.SetFocus
        End If
    End If
    FraLoteTotal.Visible = False
End Sub
Private Sub TxtLote_Change()
    FraLoteTotal.Visible = False
End Sub
Private Sub TxtLote_DblClick()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT SUM(Valor) FROM ContLancamento WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Lote = " + MSqlStr(TxtLote) + " AND Debite <> '00000-0'" + " AND Data BETWEEN " + MSqlDat(TxtData) + " AND " + MSqlDat(TxtData)
    Set TblConsTot = AbreTabela.SqlSELECT(SQL)
    LblLoteTotalDia(1) = PFormat(TblConsTot(0), "999.999.99#,##")
    Set TblConsTot = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT SUM(Valor) FROM ContLancamento WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Lote = " + MSqlStr(TxtLote) + " AND Debite <> '00000-0'" + " AND Data BETWEEN " + MSqlDat(MDataPri(TxtData)) + " AND " + MSqlDat(MDataUlt(TxtData))
    Set TblConsTot = AbreTabela.SqlSELECT(SQL)
    LblLoteTotalMes(1) = PFormat(TblConsTot(0), "999.999.99#,##")
    Set TblConsTot = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT SUM(Valor) FROM ContLancamento WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Lote = " + MSqlStr(TxtLote) + " AND Debite <> '00000-0'" + " AND Data BETWEEN " + MSqlDat(MDataPri("01/" + MRight(TxtData, "/"))) + " AND " + MSqlDat(MDataUlt("12/" + MRight(TxtData, "/")))
    Set TblConsTot = AbreTabela.SqlSELECT(SQL)
    LblLoteTotalAno(1) = PFormat(TblConsTot(0), "999.999.99#,##")
    Set TblConsTot = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    FraLoteTotal.Visible = True
End Sub
Private Sub CmdLoteTotal_Click()
    FraLoteTotal.Visible = False
End Sub
Private Sub TxtDebite_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDebite.SelStart = 0
    TxtDebite.SelLength = Len(TxtDebite)
    TxtDebite.BackColor = &H80000016
End Sub
Private Sub TxtDebite_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDebite = ""
        FocoPoint = True
        Set Foco = Me.TxtDebite
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebite_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtHistoricoCodigo <> "0001" Then
            Sendkeys "{TAB}"
        Else
            If TxtDebite <> "" Then
                TxtValor.SetFocus
            Else
                TxtCredite.SetFocus
            End If
        End If
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDebite_LostFocus()
    TxtDebite.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtDebite) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtDebite: Mascara: TxtDebite = MascRet
        DescricaoDebite
    Else
        LblDebiteDescricao.Caption = ""
    End If
    '************************************************************************************************************************
    DisplaySaldo
    '************************************************************************************************************************
End Sub
Private Sub DescricaoDebite()
    On Error Resume Next
    SQL = "SELECT * FROM ContPlano WHERE Redutor = " + MSqlStr(TxtDebite)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblDebiteDescricao.Caption = TblCons("Classificacao") + "  " + TblCons("Descricao")
        If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblCons("Padrao") And TblCons("Padrao") <> "00" Then
            MsgBox "Conta Exclusiva da Empresa : " + TblCons("Padrao"), vbInformation, "Atenção"
            TxtDebite = ""
            LblDebiteDescricao.Caption = ""
            TxtDebite.SetFocus
            Exit Sub
        End If
        If TblCons("Elementar") = "B" And TxtDebite <> "00000-0" Then
            MsgBox "Conta básica não recebe lançamento", vbExclamation, "Atenção"
            TxtDebite = ""
            LblDebiteDescricao.Caption = ""
            TxtDebite.SetFocus
            Exit Sub
        End If
        SQL = "SELECT SaldoFinal FROM ContPlanoSaldo WHERE Redutor = " + MSqlStr(TxtDebite)
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        SQL = SQL + " AND MesAno = " + MSqlStr(Format(TxtData, "MMYY"))
        Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsSdo.EOF) Then
           SaldoFinal = "Saldo: " + Trim(PFormat(Abs(TblConsSdo("SaldoFinal")), "999.999.99#,##")) + MDC(TblConsSdo("SaldoFinal"))
        Else
           SaldoFinal = "Saldo: 0,00C"
        End If
        Set TblConsSdo = Nothing
        If TxtDebite <> "00000-0" Then
           LblDebiteDescricao.Caption = LblDebiteDescricao.Caption + " [" + SaldoFinal + "]"
        Else
           LblDebiteDescricao.Caption = LblDebiteDescricao.Caption
        End If
    Else
        LblDebiteDescricao.Caption = ""
        If TxtDebite <> "" Then
            MsgBox "Debite Não Cadastrado", vbExclamation, "Atenção"
            TxtDebite = ""
            TxtDebite.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTipoMovimento_GotFocus()
    On Error Resume Next
    If Opcao = "I" Then
       If CmdLctoLote.Value = False Then
            If TxtRegistro <> "" And TxtData <> "" And TxtLote <> "" And TxtOrigem <> "" And TxtSigla <> "" Then
               CmdLctoLote.Visible = True
               TxtTipoMovimento.SetFocus
            End If
       End If
    End If
    MensStatusBar "[F1]-Grid"
    TxtTipoMovimento.SelStart = 0
    TxtTipoMovimento.SelLength = Len(TxtTipoMovimento)
    TxtTipoMovimento.BackColor = &H80000016
End Sub
Private Sub TxtTipoMovimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoMovimento = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoMovimento
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTipoMovimento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipoMovimento_LostFocus()
    TxtTipoMovimento.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoMovimento) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoMovimento: Mascara: TxtTipoMovimento = MascRet
        DescricaoTipoMovimento
    End If
End Sub
Private Sub DescricaoTipoMovimento()
    If TxtTipoMovimento = "000" Then LblTipoMovimentoDescricao.Caption = "NÃO DEFINIDO": Exit Sub
    On Error Resume Next
    SQL = "SELECT Nome,Debite,Credite FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
    Set TblConsTpMv = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsTpMv.EOF) Then
        LblTipoMovimentoDescricao.Caption = TblConsTpMv("Nome")
        If TxtDebite = "" Then TxtDebite = Right(TblConsTpMv("Debite"), 7): DescricaoDebite
        If TxtCredite = "" Then TxtCredite = Right(TblConsTpMv("Credite"), 7): DescricaoCredite
    Else
        LblTipoMovimentoDescricao.Caption = ""
        If TxtTipoMovimento <> "" Then
            MsgBox "TipoMovimento Não Cadastrado", vbExclamation, "Atenção"
            TxtTipoMovimento.SetFocus
        End If
    End If
    Set TblConsTpMv = Nothing
End Sub
Private Sub TxtSigla_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtSigla.SelStart = 0
    TxtSigla.SelLength = Len(TxtSigla)
    TxtSigla.BackColor = &H80000016
End Sub
Private Sub TxtSigla_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtSigla = ""
        FocoPoint = True
        Set Foco = Me.TxtSigla
        FrmGridContSigla.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSigla_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtSigla_LostFocus()
    TxtSigla.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtSigla) <> 0 Then
        DescricaoSigla
    End If
End Sub
Private Sub DescricaoSigla()
    If TxtSigla = "0" Then TxtSigla = "000"
    If TxtSigla = "00" Then TxtSigla = "000"
    If TxtSigla = "000" Then LblSiglaDescricao.Caption = "NÃO DEFINIDO": Exit Sub
    On Error Resume Next
    SQL = "SELECT Nome FROM ContSigla WHERE Codigo = " + MSqlStr(TxtSigla)
    Set TblConsTpMv = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsTpMv.EOF) Then
        LblSiglaDescricao.Caption = TblConsTpMv("Nome")
    Else
        LblSiglaDescricao.Caption = ""
        If TxtSigla <> "" Then
            MsgBox "Sigla Não Cadastrada", vbExclamation, "Atenção"
            TxtSigla.SetFocus
        End If
    End If
    Set TblConsTpMv = Nothing
End Sub
Private Sub TxtCredite_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCredite.SelStart = 0
    TxtCredite.SelLength = Len(TxtCredite)
    TxtCredite.BackColor = &H80000016
End Sub
Private Sub TxtCredite_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCredite = ""
        FocoPoint = True
        Set Foco = Me.TxtCredite
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCredite_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtHistoricoCodigo <> "0001" Then
            Sendkeys "{TAB}"
        Else
            If TxtCredite <> "" Then
                TxtValor.SetFocus
            Else
                TxtHistoricoCodigo.SetFocus
            End If
        End If
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCredite_LostFocus()
    TxtCredite.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCredite) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtCredite: Mascara: TxtCredite = MascRet
        DescricaoCredite
    Else
        LblCrediteDescricao.Caption = ""
    End If
    '************************************************************************************************************************
    DisplaySaldo
    '************************************************************************************************************************
End Sub
Private Sub DescricaoCredite()
    On Error Resume Next
    SQL = "SELECT * FROM ContPlano WHERE Redutor = " + MSqlStr(TxtCredite)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCrediteDescricao.Caption = TblCons("Classificacao") + "  " + TblCons("Descricao")
        If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblCons("Padrao") And TblCons("Padrao") <> "00" Then
            MsgBox "Conta Exclusiva da Empresa : " + TblCons("Padrao"), vbInformation, "Atenção"
            TxtCredite = ""
            LblCrediteDescricao.Caption = ""
            TxtCredite.SetFocus
            Exit Sub
        End If
        If TblCons("Elementar") = "B" And TxtCredite <> "00000-0" Then
            MsgBox "Conta básica não recebe lançamento", vbExclamation, "Atenção"
            TxtCredite = ""
            LblCrediteDescricao.Caption = ""
            TxtCredite.SetFocus
            Exit Sub
        End If
        SQL = "SELECT SaldoFinal FROM ContPlanoSaldo WHERE Redutor = " + MSqlStr(TxtCredite)
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        SQL = SQL + " AND MesAno = " + MSqlStr(Format(TxtData, "MMYY"))
        Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsSdo.EOF) Then
           SaldoFinal = "Saldo: " + Trim(PFormat(Abs(TblConsSdo("SaldoFinal")), "999.999.99#,##")) + MDC(TblConsSdo("SaldoFinal"))
        Else
           SaldoFinal = "Saldo: 0,00C"
        End If
        Set TblConsSdo = Nothing
        If TxtCredite <> "00000-0" Then
           LblCrediteDescricao.Caption = LblCrediteDescricao + " [" + SaldoFinal + "]"
        Else
           LblCrediteDescricao.Caption = LblCrediteDescricao
        End If
    Else
        LblCrediteDescricao.Caption = ""
        If TxtCredite <> "" Then
            MsgBox "Credite Não Cadastrado", vbExclamation, "Atenção"
            TxtCredite = ""
            TxtCredite.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtHistoricoCodigo_GotFocus()
    If TxtDebite <> "" And TxtCredite <> "" Then
        If TxtDebite = TxtCredite Then
            MsgBox "Conta debite igual a credite", vbCritical, "Atenção"
            TxtDebite.SetFocus
            Exit Sub
        End If
    End If
    MensStatusBar "[F1]-Grid"
    TxtHistoricoCodigo.SelStart = 0
    TxtHistoricoCodigo.SelLength = Len(TxtHistoricoCodigo)
    TxtHistoricoCodigo.BackColor = &H80000016
End Sub
Private Sub TxtHistoricoCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtHistoricoCodigo = ""
        FocoPoint = True
        Set Foco = Me.TxtHistoricoCodigo
        FrmGridContHistorico.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtHistoricoCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtHistoricoCodigo_LostFocus()
    TxtHistoricoCodigo.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtHistoricoCodigo) <> 0 Then
        MascTip = "####": MascCpo = TxtHistoricoCodigo: Mascara: TxtHistoricoCodigo = MascRet
        DescricaoHistoricocodigo
    End If
End Sub
Private Sub DescricaoHistoricocodigo()
    On Error Resume Next
    If Val(TxtHistoricoCodigo) = 0 Then Exit Sub
    SQL = "SELECT * FROM ContHistorico WHERE CODIGO = " + MSqlStr(TxtHistoricoCodigo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        If TxtHistorico = "" Then
            TxtHistorico = TblCons("Descricao")
        End If
    Else
        LblHistoricocodigoDescricao.Caption = ""
        If TxtHistoricoCodigo <> "" Then
            MsgBox "Historico Não Cadastrado", vbExclamation, "Atenção"
            TxtHistoricoCodigo.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtHistorico_GotFocus()
    If TxtRegistro <> "" And TxtTipoMovimento <> "" And TxtHistorico = "" Then
       TxtHistorico = LblTipoMovimentoDescricao
    End If
    TxtHistorico.SelStart = 0
    TxtHistorico.SelLength = Len(TxtHistorico)
    TxtHistorico.BackColor = &H80000016
End Sub
Private Sub TxtHistorico_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtHistorico_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtHistorico_LostFocus()
    TxtHistorico.BackColor = &H80000005
    MontarHistorico
    DescricaoDados
End Sub
Private Sub MontarHistorico()
    If InStr(TxtHistorico, "*") = 0 Then Exit Sub
    Historico = TxtHistorico
10
    For A = 1 To Len(Historico)
        If Mid(Historico, A, 1) = "*" Then
            Cpo = UCase(InputBox(Left(Historico, A - 1), "FAVOR COMPLETAR O HISTÓRICO ...", "", MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
            Historico = Left(Historico, A - 1) + Cpo + Mid(Historico, A + 1)
            TxtHistorico = Historico
            GoTo 10
        End If
    Next A
End Sub
Private Sub TxtValor_GotFocus()
    TxtValor.SelStart = 0
    TxtValor.SelLength = Len(TxtValor)
    TxtValor.BackColor = &H80000016
End Sub
Private Sub TxtValor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then
        MudouValorBase = True
        CmdOkEfetivar.SetFocus
        Exit Sub
    End If
End Sub
Private Sub TxtValor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
       MudouValorBase = True
       CmdOkEfetivar.SetFocus
       Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValor_LostFocus()
    TxtValor.BackColor = &H80000005
    If Len(TxtValor) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtValor: Mascara: TxtValor = MascRet
        '************************************************************************************************************************
        DescricaoDados
        '************************************************************************************************************************
        DisplayTotLcto
        '************************************************************************************************************************
        DisplaySaldo
        '************************************************************************************************************************
    End If
End Sub
Private Sub DisplaySaldo()
        LblVinculo.Caption = "VÍNCULO:" + MFormat(TxtValor, "999999999999#,##")
        LblCCDeb.Caption = "CC DEBITO:" + MFormat(TxtValor, "999999999999#,##")
        LblCCCre.Caption = "CC CRÉDITO:" + MFormat(TxtValor, "999999999999#,##")
        If TxtDebite = "00000-0" Then LblCCDeb.Caption = "CC DEBITO:" + MFormat(0, "999999999999#,##")
        If TxtCredite = "00000-0" Then LblCCCre.Caption = "CC CRÉDITO:" + MFormat(0, "999999999999#,##")
        AjustaCCusto_Vinculo
End Sub
Private Sub TxtEfetivado_DblClick()
    If Trim(TxtEfetivado) = "" Then TxtEfetivado = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtEfetivado) = "X" Then TxtEfetivado = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEfetivado_GotFocus()
    TxtEfetivado.SelStart = 0
    TxtEfetivado.SelLength = Len(TxtEfetivado)
    TxtEfetivado.BackColor = &H80000016
End Sub
Private Sub TxtEfetivado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEfetivado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii <> Asc("0") Then TxtEfetivado_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEfetivado_LostFocus()
    TxtEfetivado.BackColor = &H80000005
End Sub
Private Sub ChkLimpar_Click()
    TabNavegacao.Tab = 0
    If TxtRegistro.Enabled = True Then
        TxtRegistro.SetFocus
    End If
End Sub
'*********************************************************************************************************************************
Private Sub TxtCCDebite_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCCDebite.SelStart = 0
    TxtCCDebite.SelLength = Len(TxtCCDebite)
    TxtCCDebite.BackColor = &H80000016
End Sub
Private Sub TxtCCDebite_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCCDebite = ""
        FocoPoint = True
        Set Foco = Me.TxtCCDebite
        FrmGridCadCCusto.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCCDebite_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCCDebite_LostFocus()
    TxtCCDebite.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCCDebite) <> 0 Then
        MascTip = "#####": MascCpo = TxtCCDebite: Mascara: TxtCCDebite = MascRet
        DescricaoCCDebite
    End If
End Sub
Private Sub DescricaoCCDebite()
    SQL = "SELECT Nome FROM CadCCusto WHERE Codigo = " + MSqlStr(TxtCCDebite)
    Set TblConsTpMv = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsTpMv.EOF) Then
        LblCCDebiteDescricao.Caption = TblConsTpMv("Nome")
    Else
        LblCCDebiteDescricao.Caption = ""
        If TxtCCDebite <> "" Then
            MsgBox "CCDebite Não Cadastrado", vbExclamation, "Atenção"
            TxtCCDebite.SetFocus
        End If
    End If
    Set TblConsTpMv = Nothing
End Sub
'*********************************************************************************************************************************
Private Sub TxtCCCredite_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCCCredite.SelStart = 0
    TxtCCCredite.SelLength = Len(TxtCCCredite)
    TxtCCCredite.BackColor = &H80000016
End Sub
Private Sub TxtCCCredite_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCCCredite = ""
        FocoPoint = True
        Set Foco = Me.TxtCCCredite
        FrmGridCadCCusto.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCCCredite_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCCCredite_LostFocus()
    TxtCCCredite.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCCCredite) <> 0 Then
        MascTip = "#####": MascCpo = TxtCCCredite: Mascara: TxtCCCredite = MascRet
        DescricaoCCCredite
    End If
End Sub
Private Sub DescricaoCCCredite()
    SQL = "SELECT Nome FROM CadCCusto WHERE Codigo = " + MSqlStr(TxtCCCredite)
    Set TblConsTpMv = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsTpMv.EOF) Then
        LblCCCrediteDescricao.Caption = TblConsTpMv("Nome")
    Else
        LblCCCrediteDescricao.Caption = ""
        If TxtCCCredite <> "" Then
            MsgBox "CCCredite Não Cadastrado", vbExclamation, "Atenção"
            TxtCCCredite.SetFocus
        End If
    End If
    Set TblConsTpMv = Nothing
End Sub
'*********************************************************************************************************************************
'************************************************** CCUSTO ***********************************************************************
'*********************************************************************************************************************************
Private Sub CmdCCusto_GotFocus(Index As Integer)
    ScrollCCusto.Value = 0
    FraCCustoNavega.Left = 0
End Sub
Private Sub CmdCCusto_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdCCusto_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdCCusto(Index).SetFocus
End Sub
Private Sub CmdCCusto_Click(Index As Integer)
    If TxtRegistro = "" Then Exit Sub
    If ColunaCCustoSel = "" Then ColunaCCustoSel = "Sequencia"
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " ContLancamentoCCustoTmp.Sequencia As " + DBGridCCusto.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoCCustoTmp.CCusto As " + DBGridCCusto.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " CadCCusto.Nome As " + DBGridCCusto.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " CadCCusto.Referencia As " + DBGridCCusto.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoCCustoTmp.Valor As " + DBGridCCusto.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoCCustoTmp.DC As " + DBGridCCusto.Columns(5).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " ContLancamentoCCustoTmp" + " ," + Chr(13)
        SQL = SQL + " CadCCusto" + Chr(13)
        SQL = SQL + " WHERE" + Chr(13)
        SQL = SQL + " ContLancamentoCCustoTmp.CCusto = CadCCusto.Codigo " + Chr(13)
        '************************************************************************************************************************
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaCCustoSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaCCustoSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",ContLancamentoCCustoTmp.Sequencia"
        Else
            SQL = SQL + " ORDER BY ContLancamentoCCustoTmp.Sequencia"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridContLancamentoCCusto.Close
        On Error GoTo 0
        TblGridContLancamentoCCusto.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridCCusto.DataSource = TblGridContLancamentoCCusto
        If Not (TblGridContLancamentoCCusto.EOF) Then TblGridContLancamentoCCusto.MoveFirst
        '************************************************************************************************************************
        CmdCCustoDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridCCusto(0) = "" Then
        TxtGridCCusto(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtGridCCusto(0) = "" Then TxtGridCCusto(0).SetFocus: Exit Sub
    If TxtGridCCusto(1) = "" Then TxtGridCCusto(1).SetFocus: Exit Sub
    If TxtGridCCusto(2) = "" Then TxtGridCCusto(2).SetFocus: Exit Sub
    If TxtGridCCusto(3) = "" Then TxtGridCCusto(3).SetFocus: Exit Sub
    If TxtGridCCusto(4) = "" Then TxtGridCCusto(4).SetFocus: Exit Sub
    If TxtGridCCusto(5) = "" Then TxtGridCCusto(5).SetFocus: Exit Sub
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para as Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção"
        Exit Sub
    End If
    '********************************************* GRAVAR ***********************************************************************
    SQL = "DELETE ContLancamentoCCustoTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Sequencia = " + MSqlStr(TxtGridCCusto(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO ContLancamentoCCustoTmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "CCusto" + ", " + Chr(13)
        SQL = SQL + "Valor" + ", " + Chr(13)
        SQL = SQL + "DC" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridCCusto(0)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridCCusto(1)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCCusto(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridCCusto(5)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayCCusto
    '****************************************************************************************************************************
    For A = 0 To 5
        TxtGridCCusto(A) = ""
    Next A
    TxtGridCCusto(0).SetFocus
End Sub
Private Sub DisplayCCusto()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " ContLancamentoCCustoTmp.Sequencia As " + DBGridCCusto.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoCCustoTmp.CCusto As " + DBGridCCusto.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CadCCusto.Nome As " + DBGridCCusto.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CadCCusto.Referencia As " + DBGridCCusto.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoCCustoTmp.Valor As " + DBGridCCusto.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoCCustoTmp.DC As " + DBGridCCusto.Columns(5).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " ContLancamentoCCustoTmp" + " ," + Chr(13)
    SQL = SQL + " CadCCusto"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContLancamentoCCustoTmp.CCusto = CadCCusto.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY ContLancamentoCCustoTmp.Sequencia"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridContLancamentoCCusto.Close
    On Error GoTo 0
    TblGridContLancamentoCCusto.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridCCusto.DataSource = TblGridContLancamentoCCusto
    If Not (TblGridContLancamentoCCusto.EOF) Then TblGridContLancamentoCCusto.MoveLast
    '****************************************************************************************************************************
    CmdCCustoScroll.Min = 1
    If TblGridContLancamentoCCusto.RecordCount > 2 Then
        CmdCCustoScroll.Max = TblGridContLancamentoCCusto.RecordCount
    Else
        CmdCCustoScroll.Max = 2
    End If
    CmdCCustoScroll.Value = CmdCCustoScroll.Max
    '****************************************************************************************************************************
    DisplayTotCC
    '****************************************************************************************************************************
End Sub
Private Sub CmdCCustoFirst_Click()
    On Error Resume Next
    If Not (TblGridContLancamentoCCusto.EOF) Then TblGridContLancamentoCCusto.MoveFirst
    CmdCCustoFirst.SetFocus
    '****************************************************************************************************************************
    CmdCCustoScroll.Min = 1
    CmdCCustoScroll.Value = 1
    CmdCCustoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdCCustoPrevious_Click()
    On Error Resume Next
    If Not TblGridContLancamentoCCusto.BOF Then TblGridContLancamentoCCusto.MovePrevious
    If DBGridCCusto.Row < 0 Then TblGridContLancamentoCCusto.MoveFirst
    CmdCCustoPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdCCustoScroll.Value > CmdCCustoScroll.Min Then CmdCCustoScroll.Value = CmdCCustoScroll.Value - 1
    CmdCCustoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdCCustoNext_Click()
    On Error Resume Next
    If Not TblGridContLancamentoCCusto.EOF Then TblGridContLancamentoCCusto.MoveNext
    If DBGridCCusto.Row < 0 Then TblGridContLancamentoCCusto.MoveLast
    CmdCCustoNext.SetFocus
    '****************************************************************************************************************************
    If CmdCCustoScroll.Value > CmdCCustoScroll.Min Then CmdCCustoScroll.Value = CmdCCustoScroll.Value + 1
    CmdCCustoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdCCustoLast_Click()
    On Error Resume Next
    If Not (TblGridContLancamentoCCusto.EOF) Then TblGridContLancamentoCCusto.MoveLast
    CmdCCustoLast.SetFocus
    '****************************************************************************************************************************
    CmdCCustoScroll.Min = 1
    CmdCCustoScroll.Value = CmdCCustoScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdCCustoScroll_Scroll()
    On Error Resume Next
    If Not (TblGridContLancamentoCCusto.EOF) Then TblGridContLancamentoCCusto.MoveFirst
    For A = 1 To CmdCCustoScroll.Value - 1
        If Not TblGridContLancamentoCCusto.EOF Then TblGridContLancamentoCCusto.MoveNext
    Next A
    If DBGridCCusto.Row < 0 Then TblGridContLancamentoCCusto.MoveLast
    CmdCCustoDisp
End Sub
Private Sub CmdCCustoDisp()
    On Error Resume Next
    ColunaCCustoSel = DBGridCCusto.Columns(DBGridCCusto.SelStartCol).DataField
    CmdCCusto(2).ToolTipText = "Classificar por " + ColunaCCustoSel
    On Error Resume Next
    For A = 0 To 5
        TxtGridCCusto(A) = DBGridCCusto.Columns(A)
    Next A
End Sub
Private Sub DBGridCCusto_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaCCustoSel = DBGridCCusto.Columns(DBGridCCusto.SelStartCol).DataField
    CmdCCusto(2).ToolTipText = "Classificar por " + ColunaCCustoSel
    On Error Resume Next
    For A = 0 To 5
        TxtGridCCusto(A) = DBGridCCusto.Columns(A)
    Next A
    TxtGridCCusto(0).SetFocus
End Sub
Private Sub TxtGridCCusto_GotFocus(Index As Integer)
    If Index = 0 Then
        TxtGridCCusto(0).ToolTipText = "Sequencial automático - Branquear para Sair"
        If (TxtGridCCusto(Index) = "" Or Val(TxtGridCCusto(Index)) = 0) Then
            SQL = "SELECT Max(Sequencia) FROM ContLancamentoCCustoTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons(0)) Then
                Sequencial = 1
            Else
                Sequencial = TblCons(0) + 1
            End If
            Set TblCons = Nothing
            TxtGridCCusto(0) = MFormat(Sequencial, "#####")
            '********************************************************************************************************************
            SQL = "SELECT Max(Sequencia) FROM ContLancamentoCCustoTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblCons(0))) Then
                If Sequencia < TblCons(0) + 1 Then
                    Sequencia = TblCons(0) + 1
                    TxtGridCCusto(0) = MFormat(Sequencial, "#####")
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
    If Index = 1 Then
        If Trim(TxtOrigem) <> "" Then TxtGridCCusto(Index) = MFormat(TxtOrigem, "#####")
    End If
    '****************************************************************************************************************************
    If Index = 1 Then
        MensStatusBar "[F1]-Grid"
    End If
    '****************************************************************************************************************************
    TxtGridCCusto(Index).SelStart = 0
    TxtGridCCusto(Index).SelLength = Len(TxtGridCCusto(Index))
    TxtGridCCusto(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridCCusto(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollCCusto.Value = ScrollPosicao
    FraCCustoNavega.Left = -ScrollCCusto.Value
End Sub
Private Sub TxtGridCCusto_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 1 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridCCusto(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridCCusto(Index)
            FrmGridCadCCusto.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridCCusto_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 1 Then TxtGridCCusto(4).SetFocus: Exit Sub
        If Index = 0 And TxtGridCCusto(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 5 Then
            CmdCCusto(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 5 Then
        If Not (KeyAscii = Asc("D") Or KeyAscii = Asc("C")) Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridCCusto_LostFocus(Index As Integer)
    Dim Masc(5) As String
    Masc(0) = "#####"                   'Sequencia
    Masc(1) = "#####"                   'CCusto
    Masc(2) = ""                        'Nome
    Masc(3) = ""                        'Referencia
    Masc(4) = "999999999999#,##"        'Valor
    Masc(5) = ""                        'DC
    TxtGridCCusto(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridCCusto(0) = "" And FocoPoint = False Then
        For A = 0 To 5
            TxtGridCCusto(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridCCusto(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridCCusto(Index): Mascara: TxtGridCCusto(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " ContLancamentoCCustoTmp.Sequencia As " + DBGridCCusto.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoCCustoTmp.CCusto As " + DBGridCCusto.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CadCCusto.Nome As " + DBGridCCusto.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " CadCCusto.Referencia As " + DBGridCCusto.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoCCustoTmp.Valor As " + DBGridCCusto.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoCCustoTmp.DC As " + DBGridCCusto.Columns(5).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " ContLancamentoCCustoTmp" + " ," + Chr(13)
            SQL = SQL + " CadCCusto"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " ContLancamentoCCustoTmp.CCusto = CadCCusto.Codigo " + Chr(13)
            SQL = SQL + " AND  ContLancamentoCCustoTmp.Sequencia = " + MSqlStr(TxtGridCCusto(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 5
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridCCusto(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridCCusto(A): Mascara: TxtGridCCusto(A) = MascRet
                        End If
                    Else
                        TxtGridCCusto(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
        If Index = 1 Then
            TxtGridCCusto(Index) = Vinculo_CCusto(TxtGridCCusto(Index))
            SQL = "SELECT Nome,Referencia FROM CadCCusto" + Chr(13)
            SQL = SQL + "WHERE " + Chr(13)
            SQL = SQL + "Codigo = " + MSqlStr(TxtGridCCusto(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                MsgBox "Não Cadastrado", vbInformation, "Atenção"
                TxtGridCCusto(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            Else
                TxtGridCCusto(Index + 1) = TblCons("Nome")
                TxtGridCCusto(Index + 2) = TblCons("Referencia")
                Set TblCons = Nothing
            End If
        End If
    End If
End Sub
'*********************************************************************************************************************************
'************************************************** VINCULO **********************************************************************
'*********************************************************************************************************************************
Private Sub CmdVinculo_GotFocus(Index As Integer)
    ScrollVinculo.Value = 0
    FraVinculoNavega.Left = 0
End Sub
Private Sub CmdVinculo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdVinculo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdVinculo(Index).SetFocus
End Sub
Private Sub CmdVinculo_Click(Index As Integer)
    If MNull(TxtRegistro) = "" Then Exit Sub
    If ColunaVinculoSel = "" Then ColunaVinculoSel = "Sequencia"
    If Index = 3 Then
        If TxtGridVinculo(0) = "" Then
            Me.Hide
            MsgBox "Selecione uma Sequência ...", vbExclamation, "Atenção"
            Me.Show
            DoEvents
            Exit Sub
        End If
        '00       LANÇAMENTO DIRETO
        '10       COMPRAS E GEMS ENTRADAS(COMPRA)
        '11       COMPRAS E GEMS ENTRADAS(ICMS)
        '12       COMPRAS E GEMS ENTRADAS(IPI)
        '13       COMPRAS E GEMS ENTRADAS(PIS)
        '14       COMPRAS E GEMS ENTRADAS(COFINS)
        '20       FINANCEIRO/DIRETO
        '21       FINANCEIRO/FOLHA
        '22       FINANCEIRO/PAGAR-PAGAMENTO
        '23       FINANCEIRO/PAGAR-JUROS
        '24       FINANCEIRO/PAGAR-DESCONTOS
        '25       FINANCEIRO/RECEBER-RECEBIMENTO
        '26       FINANCEIRO/RECEBER-JUROS
        '27       FINANCEIRO/RECEBER-DESCONTOS
        '28       FINANCEIRO/CPC
        '30       FOLHA DE PAGAMENTO
        '40       MOVIMENTAÇÃO ALMOXARIFADO(GEMS)
        '50       ATIVO FIXO E PATRIMÔNIO
        '60       VENDAS E PEDIDOS(FATURAMENTO)
        '61       VENDAS E PEDIDOS(ICMS)
        '62       VENDAS E PEDIDOS(IPI)
        '63       VENDAS E PEDIDOS(PIS)
        '64       VENDAS E PEDIDOS(COFINS)
        '70       VENDAS E ECFS(FATURAMENTO)
        '71       VENDAS E ECFS(ICMS)
        '72       VENDAS E ECFS(IPI)
        '73       VENDAS E ECFS(PIS)
        '74       VENDAS E ECFS(COFINS)
        '************************************************************************************************************************
        ListaSistema.Clear
        '************************************************************************************************************************
        If TxtGridVinculo(1) = "10" Then ListaSistema.AddItem ("GEMS             : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "11" Then ListaSistema.AddItem ("GEMS             : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "12" Then ListaSistema.AddItem ("GEMS             : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "13" Then ListaSistema.AddItem ("GEMS             : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "14" Then ListaSistema.AddItem ("GEMS             : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "20" Then ListaSistema.AddItem ("FINANCEIRO       : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "22" Then ListaSistema.AddItem ("CONTAS A PAGAR   : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "23" Then ListaSistema.AddItem ("CONTAS A PAGAR   : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "24" Then ListaSistema.AddItem ("CONTAS A PAGAR   : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "25" Then ListaSistema.AddItem ("CONTAS A RECEBER : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "26" Then ListaSistema.AddItem ("CONTAS A RECEBER : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "27" Then ListaSistema.AddItem ("CONTAS A RECEBER : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "40" Then ListaSistema.AddItem ("ALMOXARIFADO     : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "60" Then ListaSistema.AddItem ("PEDIDO/FATURAM   : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "61" Then ListaSistema.AddItem ("PEDIDO/ICMS      : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "62" Then ListaSistema.AddItem ("PEDIDO/IPI       : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "63" Then ListaSistema.AddItem ("PEDIDO/PIS       : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "64" Then ListaSistema.AddItem ("PEDIDO/COFINS    : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "71" Then ListaSistema.AddItem ("ECF/FATURAM      : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "71" Then ListaSistema.AddItem ("ECF/ICMS         : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "72" Then ListaSistema.AddItem ("ECF/IPI          : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "73" Then ListaSistema.AddItem ("ECF/PIS          : " + TxtGridVinculo(3))
        If TxtGridVinculo(1) = "74" Then ListaSistema.AddItem ("ECF/COFINS       : " + TxtGridVinculo(3))
        '************************************************************************************************************************
        If InStr(TxtGridVinculo(11), UCase("FIN:")) <> 0 Then ListaSistema.AddItem ("FINANCEIRO       : " + Mid(TxtGridVinculo(11), InStr(TxtGridVinculo(11), "FIN:") + 4, 6))
        If InStr(TxtGridVinculo(11), UCase("GEMS:")) <> 0 Then ListaSistema.AddItem ("GEMS             : " + Mid(TxtGridVinculo(11), InStr(TxtGridVinculo(11), "GEMS:") + 5, 8))
        FraConsulta.Visible = True
        ListaSistema.SetFocus
        Exit Sub
    End If
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " ContLancamentoVinculoTmp.Sequencia As " + DBGridVinculo.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoVinculoTmp.Tipo As " + DBGridVinculo.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoVinc.Nome As " + DBGridVinculo.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoVinculoTmp.RefReg As " + DBGridVinculo.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoVinculoTmp.Valor As " + DBGridVinculo.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoVinculoTmp.ValorDoc As " + DBGridVinculo.Columns(5).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoVinculoTmp.EmprReg As " + DBGridVinculo.Columns(6).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoVinculoTmp.Documento As " + DBGridVinculo.Columns(7).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoVinculoTmp.RefCod As " + DBGridVinculo.Columns(8).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoVinculoTmp.RefNom As " + DBGridVinculo.Columns(9).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoVinculoTmp.RefCpf As " + DBGridVinculo.Columns(10).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoVinculoTmp.RefAux As " + DBGridVinculo.Columns(11).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoVinculoTmp.RefTipo As " + DBGridVinculo.Columns(12).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " ContLancamentoVinculoTmp" + " ," + Chr(13)
        SQL = SQL + " ContLancamentoVinc"
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " ContLancamentoVinculoTmp.Tipo = ContLancamentoVinc.Registro " + Chr(13)
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaVinculoSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaVinculoSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",ContLancamentoVinculoTmp.Sequencia"
        Else
            SQL = SQL + " ORDER BY ContLancamentoVinculoTmp.Sequencia"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridContLancamentoVinculo.Close
        On Error GoTo 0
        TblGridContLancamentoVinculo.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridVinculo.DataSource = TblGridContLancamentoVinculo
        If Not (TblGridContLancamentoVinculo.EOF) Then TblGridContLancamentoVinculo.MoveFirst
        '************************************************************************************************************************
        CmdVinculoDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridVinculo(0) = "" Then
        TxtGridVinculo(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtGridVinculo(0) = "" Then TxtGridVinculo(0).SetFocus: Exit Sub      'Sequencia
    If TxtGridVinculo(1) = "" Then TxtGridVinculo(1).SetFocus: Exit Sub      'Tipo
    If TxtGridVinculo(3) = "" Then TxtGridVinculo(3) = TxtRegistro           'RefReg
    If TxtGridVinculo(4) = "" Then TxtGridVinculo(4).SetFocus: Exit Sub      'Valor
    If TxtGridVinculo(5) = "" Then TxtGridVinculo(5) = TxtGridVinculo(4)     'ValorDoc
    If TxtGridVinculo(6) = "" Then TxtGridVinculo(6) = TblWorkEmp("Empresa") 'EmprReg
   'If TxtGridVinculo(7) = "" Then TxtGridVinculo(7).SetFocus: Exit Sub      'Documento
    If TxtGridVinculo(8) = "" Then TxtGridVinculo(8) = "00000"               'RefCod
    If TxtGridVinculo(9) = "" Then TxtGridVinculo(9) = "NÃO DEFINIDO"        'RefNom
    If TxtGridVinculo(10) = "" Then TxtGridVinculo(10) = "0000000000"        'RefCpf
   'If TxtGridVinculo(11) = "" Then TxtGridVinculo(11).SetFocus: Exit Sub    'RefAux
   'If TxtGridVinculo(12) = "" Then TxtGridVinculo(12).SetFocus: Exit Sub    'RefTipo
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para as Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção"
        Exit Sub
    End If
    '********************************************* GRAVAR ***********************************************************************
    SQL = "DELETE ContLancamentoVinculoTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Sequencia = " + MSqlStr(TxtGridVinculo(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO ContLancamentoVinculoTmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "Tipo" + ", " + Chr(13)
        SQL = SQL + "RefReg" + ", " + Chr(13)
        SQL = SQL + "Valor" + ", " + Chr(13)
        SQL = SQL + "ValorDoc" + ", " + Chr(13)
        SQL = SQL + "EmprReg" + ", " + Chr(13)
        SQL = SQL + "Documento" + ", " + Chr(13)
        SQL = SQL + "RefCod" + ", " + Chr(13)
        SQL = SQL + "RefNom" + ", " + Chr(13)
        SQL = SQL + "RefCpf" + ", " + Chr(13)
        SQL = SQL + "RefAux" + ", " + Chr(13)
        SQL = SQL + "RefTipo" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)            'Registro
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)  'Empresa
        SQL = SQL + MSqlStr(TxtGridVinculo(0)) + ", " + Chr(13)      'Sequencia
        SQL = SQL + MSqlStr(TxtGridVinculo(1)) + ", " + Chr(13)      'Tipo
        SQL = SQL + MSqlStr(TxtGridVinculo(3)) + ", " + Chr(13)      'RefReg
        SQL = SQL + MSqlNum(TxtGridVinculo(4)) + ", " + Chr(13)      'Valor
        SQL = SQL + MSqlNum(TxtGridVinculo(5)) + ", " + Chr(13)      'ValorDoc
        SQL = SQL + MSqlStr(TxtGridVinculo(6)) + ", " + Chr(13)      'EmprReg
        SQL = SQL + MSqlStr(TxtGridVinculo(7)) + ", " + Chr(13)      'Documento
        SQL = SQL + MSqlStr(TxtGridVinculo(8)) + ", " + Chr(13)      'RefCod
        SQL = SQL + MSqlStr(TxtGridVinculo(9)) + ", " + Chr(13)      'RefNom
        SQL = SQL + MSqlStr(TxtGridVinculo(10)) + ", " + Chr(13)     'RefCpf
        SQL = SQL + MSqlStr(TxtGridVinculo(11)) + ", " + Chr(13)     'RefAux
        SQL = SQL + MSqlStr(TxtGridVinculo(12)) + ") " + Chr(13)     'RefTipo
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayVinculo
    '****************************************************************************************************************************
    For A = 0 To 12
        TxtGridVinculo(A) = ""
    Next A
    TxtGridVinculo(0).SetFocus
End Sub
Private Sub ListaSistema_DblClick()
    Sistema = ListaSistema.List(ListaSistema.ListIndex)
    If InStr(Sistema, "GEMS") <> 0 Then
        Transfer = "CONTABIL"
        FrmEstGems.TxtRegistro = Right(Sistema, 16)
        FrmEstGems.Show
    End If
    If InStr(Sistema, "PAGAR") <> 0 Then
        Transfer = "CONTABIL"
        FrmCapProcesso.TxtProcesso = Right(Sistema, 9)
        FrmCapProcesso.Show
    End If
    If InStr(Sistema, "FINANCEIRO") <> 0 Then
        Transfer = "CONTABIL"
        FrmFinMovimento.TxtRegistro = Right(Sistema, 6)
        FrmFinMovimento.Show
    End If
    If InStr(Sistema, "ALMOXARIFADO") <> 0 Then
        Transfer = "CONTABIL"
        FrmEstGems.TxtRegistro = Right(Sistema, 16)
        FrmEstGems.Show
    End If
    If InStr(Sistema, "CAF") <> 0 Then
        Transfer = "CONTABIL"
        FrmCafBens.TxtRegistro = Right(Sistema, 8)
        FrmCafBens.Show
    End If
    If InStr(Sistema, "PEDIDO") <> 0 Then
        Transfer = "CONTABIL"
        FrmVendaPedido.TxtRegistro = Right(Sistema, 8)
        FrmVendaPedido.Show
    End If
    If InStr(Sistema, "ECF") <> 0 Then
        Transfer = "CONTABIL"
        FrmVendaEcf.TxtRegistro = Right(Sistema, 8)
        FrmVendaEcf.Show
    End If
End Sub
Private Sub CmdCancel_Click()
    ListaSistema.Clear
    FraConsulta.Visible = False
    CmdVinculo(3).SetFocus
End Sub
Private Sub DisplayVinculo()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " ContLancamentoVinculoTmp.Sequencia As " + DBGridVinculo.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoVinculoTmp.Tipo As " + DBGridVinculo.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoVinc.Nome As " + DBGridVinculo.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoVinculoTmp.RefReg As " + DBGridVinculo.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoVinculoTmp.Valor As " + DBGridVinculo.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoVinculoTmp.ValorDoc As " + DBGridVinculo.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoVinculoTmp.EmprReg As " + DBGridVinculo.Columns(6).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoVinculoTmp.Documento As " + DBGridVinculo.Columns(7).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoVinculoTmp.RefCod As " + DBGridVinculo.Columns(8).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoVinculoTmp.RefNom As " + DBGridVinculo.Columns(9).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoVinculoTmp.RefCpf As " + DBGridVinculo.Columns(10).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoVinculoTmp.RefAux As " + DBGridVinculo.Columns(11).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoVinculoTmp.RefTipo As " + DBGridVinculo.Columns(12).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " ContLancamentoVinculoTmp , ContLancamentoVinc" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContLancamentoVinculoTmp.Tipo = ContLancamentoVinc.Registro " + Chr(13)
    SQL = SQL + " ORDER BY ContLancamentoVinculoTmp.Sequencia"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridContLancamentoVinculo.Close
    On Error GoTo 0
    TblGridContLancamentoVinculo.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridVinculo.DataSource = TblGridContLancamentoVinculo
    If Not (TblGridContLancamentoVinculo.EOF) Then TblGridContLancamentoVinculo.MoveLast
    '****************************************************************************************************************************
    CmdVinculoScroll.Min = 1
    If TblGridContLancamentoVinculo.RecordCount > 2 Then
        CmdVinculoScroll.Max = TblGridContLancamentoVinculo.RecordCount
    Else
        CmdVinculoScroll.Max = 2
    End If
    CmdVinculoScroll.Value = CmdVinculoScroll.Max
    '****************************************************************************************************************************
    DisplayTotVinc
    '****************************************************************************************************************************
End Sub
Private Sub CmdVinculoFirst_Click()
    On Error Resume Next
    If Not (TblGridContLancamentoVinculo.EOF) Then TblGridContLancamentoVinculo.MoveFirst
    CmdVinculoFirst.SetFocus
    '****************************************************************************************************************************
    CmdVinculoScroll.Min = 1
    CmdVinculoScroll.Value = 1
    CmdVinculoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdVinculoPrevious_Click()
    On Error Resume Next
    If Not TblGridContLancamentoVinculo.BOF Then TblGridContLancamentoVinculo.MovePrevious
    If DBGridVinculo.Row < 0 Then TblGridContLancamentoVinculo.MoveFirst
    CmdVinculoPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdVinculoScroll.Value > CmdVinculoScroll.Min Then CmdVinculoScroll.Value = CmdVinculoScroll.Value - 1
    CmdVinculoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdVinculoNext_Click()
    On Error Resume Next
    If Not TblGridContLancamentoVinculo.EOF Then TblGridContLancamentoVinculo.MoveNext
    If DBGridVinculo.Row < 0 Then TblGridContLancamentoVinculo.MoveLast
    CmdVinculoNext.SetFocus
    '****************************************************************************************************************************
    If CmdVinculoScroll.Value > CmdVinculoScroll.Min Then CmdVinculoScroll.Value = CmdVinculoScroll.Value + 1
    CmdVinculoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdVinculoLast_Click()
    On Error Resume Next
    If Not (TblGridContLancamentoVinculo.EOF) Then TblGridContLancamentoVinculo.MoveLast
    CmdVinculoLast.SetFocus
    '****************************************************************************************************************************
    CmdVinculoScroll.Min = 1
    CmdVinculoScroll.Value = CmdVinculoScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdVinculoScroll_Scroll()
    On Error Resume Next
    If Not (TblGridContLancamentoVinculo.EOF) Then TblGridContLancamentoVinculo.MoveFirst
    For A = 1 To CmdVinculoScroll.Value - 1
        If Not TblGridContLancamentoVinculo.EOF Then TblGridContLancamentoVinculo.MoveNext
    Next A
    If DBGridVinculo.Row < 0 Then TblGridContLancamentoVinculo.MoveLast
    CmdVinculoDisp
End Sub
Private Sub CmdVinculoDisp()
    On Error Resume Next
    ColunaVinculoSel = DBGridVinculo.Columns(DBGridVinculo.SelStartCol).DataField
    CmdVinculo(2).ToolTipText = "Classificar por " + ColunaVinculoSel
    On Error Resume Next
    For A = 0 To 12
        TxtGridVinculo(A) = DBGridVinculo.Columns(A)
    Next A
End Sub
Private Sub DBGridVinculo_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaVinculoSel = DBGridVinculo.Columns(DBGridVinculo.SelStartCol).DataField
    CmdVinculo(2).ToolTipText = "Classificar por " + ColunaVinculoSel
    On Error Resume Next
    For A = 0 To 12
        TxtGridVinculo(A) = DBGridVinculo.Columns(A)
    Next A
    '****************************************************************************************************************************
    If TxtGridVinculo(1) = "30" Then
        CmdVinculo(3).Visible = False
    Else
        CmdVinculo(3).Visible = True
    End If
    '****************************************************************************************************************************
    TxtGridVinculo(0).SetFocus
End Sub
Private Sub CmdTipoOk_Click()
    FraTipo.Visible = False
    TxtGridVinculo(8).SetFocus
End Sub
Private Sub TxtGridVinculo_GotFocus(Index As Integer)
    If Index = 0 Then
        TxtGridVinculo(0).ToolTipText = "Sequencial automático - Branquear para sair"
        If (TxtGridVinculo(Index) = "" Or Val(TxtGridVinculo(Index)) = 0) Then
            SQL = "SELECT Max(Sequencia) FROM ContLancamentoVinculoTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons(0)) Then
                Sequencial = 1
            Else
                Sequencial = TblCons(0) + 1
            End If
            Set TblCons = Nothing
            TxtGridVinculo(0) = MFormat(Sequencial, "#####")
            '********************************************************************************************************************
            SQL = "SELECT Max(Sequencia) FROM ContLancamentoVinculoTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblCons(0))) Then
                If Sequencia < TblCons(0) + 1 Then
                    Sequencia = TblCons(0) + 1
                    TxtGridVinculo(0) = MFormat(Sequencial, "#####")
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
    '****************************************************************************************************************************
    If Index = 1 Or Index = 8 Then
        BuscaVinculo = ""
        MensStatusBar "[F1]-Grid"
    End If
1000
    '****************************************************************************************************************************
    TxtGridVinculo(Index).SelStart = 0
    TxtGridVinculo(Index).SelLength = Len(TxtGridVinculo(Index))
    TxtGridVinculo(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridVinculo(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollVinculo.Value = ScrollPosicao
    FraVinculoNavega.Left = -ScrollVinculo.Value
End Sub
Private Sub TxtGridVinculo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 1 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridVinculo(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridVinculo(Index)
            FrmGridContLancamentoVinc.Show
        End If
    End If
    If Index = 8 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridVinculo(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridVinculo(Index)
            BuscaVinculo = ""
            BuscaVinculoOk = ""
            BuscaCodigo = ""
            Ms = "1-FORNECEDOR" + Chr(13) + "2-DESTINATARIO" + Chr(13) + Chr(13)
            Ms = Ms + "EXEMPLO : 1 000019 ou 1,19 ou 1/1-9 ou 1+00001-9" + Chr(13)
            Ms = Ms + "Use espaço,barra,virgula,ponto,qq caractere para separar" + Chr(13)
            Ms = Ms + "o tipo do código ou apenas o Tipo para Localizar no Grid"
100
            Busca = UCase(InputBox(Ms, "", "", MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
            BuscaVinculo = Left(Busca, 1)
            If Len(Busca) > 1 Then
                BuscaCodigo = MFormat(Mid(Busca, 3), "#####-#")
            End If
            If BuscaVinculo = "1" Then
                BuscaVinculoOk = BuscaVinculo
                If BuscaCodigo = "" Then
                   FrmGridCadFornecedor.Show
                Else
                   TxtGridVinculo(Index) = BuscaCodigo
                End If
            End If
            If BuscaVinculo = "2" Then
                BuscaVinculoOk = BuscaVinculo
                If BuscaCodigo = "" Then
                   FrmGridCadDestinatario.Show
                Else
                    TxtGridVinculo(Index) = BuscaCodigo
                End If
            End If
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridVinculo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridVinculo(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
       'If Index = 1 Then TxtGridVinculo(3).SetFocus: Exit Sub
        If Index = 1 Then TxtGridVinculo(4).SetFocus: Exit Sub
        If Index = 12 Then
            CmdVinculo(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridVinculo_LostFocus(Index As Integer)
    Dim Masc(12) As String
    Masc(0) = "#####"                   'Sequencia
    Masc(1) = "##"                      'Tipo
    Masc(2) = ""                        'Nome
    Masc(3) = ""                        'RefReg
    Masc(4) = "99999999#,##"            'Valor
    Masc(5) = "99999999#,##"            'ValorDoc
    Masc(6) = "##"                      'EmprReg
    Masc(7) = ""                        'Documento
    Masc(8) = ""                        'RefCod
    Masc(9) = ""                        'RefNom
    Masc(10) = ""                       'RefCpf
    Masc(11) = ""                       'RefAux
    Masc(12) = ""                       'RefTipo
    '****************************************************************************************************************************
    TxtGridVinculo(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridVinculo(0) = "" And FocoPoint = False Then
        For A = 0 To 12
            TxtGridVinculo(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridVinculo(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridVinculo(Index): Mascara: TxtGridVinculo(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " ContLancamentoVinculoTmp.Sequencia As " + DBGridVinculo.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoVinculoTmp.Tipo As " + DBGridVinculo.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoVinc.Nome As " + DBGridVinculo.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoVinculoTmp.RefReg As " + DBGridVinculo.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoVinculoTmp.Valor As " + DBGridVinculo.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoVinculoTmp.ValorDoc As " + DBGridVinculo.Columns(5).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoVinculoTmp.EmprReg As " + DBGridVinculo.Columns(6).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoVinculoTmp.Documento As " + DBGridVinculo.Columns(7).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoVinculoTmp.RefCod As " + DBGridVinculo.Columns(8).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoVinculoTmp.RefNom As " + DBGridVinculo.Columns(9).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoVinculoTmp.RefCpf As " + DBGridVinculo.Columns(10).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoVinculoTmp.RefAux As " + DBGridVinculo.Columns(11).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoVinculoTmp.RefTipo As " + DBGridVinculo.Columns(12).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " ContLancamentoVinculoTmp" + " ," + Chr(13)
            SQL = SQL + " ContLancamentoVinc"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " ContLancamentoVinculoTmp.Tipo = ContLancamentoVinc.Registro " + Chr(13)
            SQL = SQL + " AND  ContLancamentoVinculoTmp.Sequencia = " + MSqlStr(TxtGridVinculo(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 12
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridVinculo(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridVinculo(A): Mascara: TxtGridVinculo(A) = MascRet
                        End If
                    Else
                        TxtGridVinculo(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
        '************************************************************************************************************************
        If Index = 1 Then
            MascCpo = TxtGridVinculo(Index): Mascara: TxtGridVinculo(Index) = MascRet
            If TxtVinculado >= "1" And TxtVinculado <= "7" Then
                If TxtGridVinculo(Index) = "00" Then
                    MsgBox "Lançamento Vinculado - Somente Carga Direta", vbExclamation, "Atenção"
                    TxtGridVinculo(Index) = "00"
                End If
            End If
            '********************************************************************************************************************
            SQL = "SELECT * FROM ContLancamentoVinc WHERE Registro = " + AspTip + TxtGridVinculo(Index) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                MsgBox "Não Cadastrado", vbInformation, "Atenção"
                TxtGridVinculo(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            Else
                TxtGridVinculo(Index + 1) = TblCons("Nome")
            End If
            Set TblCons = Nothing
        End If
        '************************************************************************************************************************
        If Index = 8 Then
           If BuscaVinculoOk = "1" Then
                SQL = "SELECT Razao,CnpjCpf from CadFornecedor WHERE Codigo = " + MSqlStr(TxtGridVinculo(Index))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    MsgBox "Não Cadastrado", vbInformation, "Atenção"
                    TxtGridVinculo(Index).SetFocus
                    Set TblCons = Nothing
                    Exit Sub
                Else
                    TxtGridVinculo(Index + 1) = TblCons("Razao")
                    TxtGridVinculo(Index + 2) = TblCons("CnpjCpf")
                    Set TblCons = Nothing
                    TxtGridVinculo(11).SetFocus
                End If
            End If
            If BuscaVinculoOk = "2" Then
                SQL = "SELECT Razao,CnpjCpf from CadDestinatario WHERE Codigo = " + MSqlStr(TxtGridVinculo(Index))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    MsgBox "Não Cadastrado", vbInformation, "Atenção"
                    TxtGridVinculo(Index).SetFocus
                    Set TblCons = Nothing
                    Exit Sub
                Else
                    TxtGridVinculo(Index + 1) = TblCons("Razao")
                    TxtGridVinculo(Index + 2) = TblCons("CnpjCpf")
                    Set TblCons = Nothing
                    TxtGridVinculo(11).SetFocus
                End If
            End If
        End If
        '************************************************************************************************************************
    End If
End Sub

'*********************************************************************************************************************************
'************************************************* LOTE **************************************************************************
'*********************************************************************************************************************************
Private Sub CmdLctoLote_Click()
    '*****************************************************************************************************************************
    FraLctoLote.Visible = True
    '*****************************************************************************************************************************
    CmdLctoLote.Visible = False
    '*****************************************************************************************************************************
    ChkLimpar.Value = 1
    '*****************************************************************************************************************************
    '********************************************* LOTE **************************************************************************
    '*****************************************************************************************************************************
    ScrollLote = 0
    For A = 0 To 7
        TxtGridLote(A) = ""
    Next A
    '*****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE ContLancamentoLoteTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '*****************************************************************************************************************************
    On Error Resume Next
    TblGridContLancamentoLote.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridContLancamentoLote.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridLote.DataSource = TblGridContLancamentoLote
    '*****************************************************************************************************************************
    CmdProximoLote_Click
    CmdLote_Click (0)
End Sub
Private Sub CmdLote_GotFocus(Index As Integer)
    ScrollLote.Value = 0
    FraLoteNavega.Left = 0
End Sub
Private Sub CmdLote_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdLote_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdLote(Index).SetFocus
End Sub
Private Sub CmdLote_Click(Index As Integer)
    If TxtRegistro = "" Then Exit Sub
    If ColunaLoteSel = "" Then ColunaLoteSel = "Sequencia"
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " ContLancamentoLoteTmp.Sequencia As " + DBGridLote.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoLoteTmp.TipoMovimento As " + DBGridLote.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoLoteTmp.Conta As " + DBGridLote.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " ContPlano.Classificacao||' '||INITCAP(ContPlano.Descricao) As " + DBGridLote.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoLoteTmp.Valor As " + DBGridLote.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoLoteTmp.DC As " + DBGridLote.Columns(5).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoLoteTmp.HistoricoCodigo As " + DBGridLote.Columns(6).DataField + " , " + Chr(13)
        SQL = SQL + " ContLancamentoLoteTmp.Historico As " + DBGridLote.Columns(7).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  ContLancamentoLoteTmp,ContPlano" + Chr(13)
        SQL = SQL + " WHERE ContLancamentoLoteTmp.Conta = ContPlano.Redutor" + Chr(13)
        SQL = SQL + " AND   ContPlano.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        '---------------------------------------------------------
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaLoteSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaLoteSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",ContLancamentoLoteTmp.Sequencia"
        
        Else
            SQL = SQL + " ORDER BY ContLancamentoLoteTmp.Sequencia"
        End If
        '---------------------------------------------------------
        On Error Resume Next
        TblGridContLancamentoLote.Close
        On Error GoTo 0
        TblGridContLancamentoLote.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridLote.DataSource = TblGridContLancamentoLote
        If Not (TblGridContLancamentoLote.EOF) Then TblGridContLancamentoLote.MoveFirst
        '---------------------------------------------------------
        CmdLoteDisp
        '---------------------------------------------------------
        Exit Sub
    End If
    If TxtGridLote(0) = "" Then
        On Error Resume Next
        For A = 0 To 7
            TxtGridLote(A).Enabled = True
        Next A

        TxtGridLote(0).SetFocus
        Exit Sub
    End If
    '-----------------------------------------
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para as Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção"
        Exit Sub
    End If
    '-----------------------------------------
    If TxtGridLote(0).Text = "" Then TxtGridLote(0).SetFocus: Exit Sub
    If TxtGridLote(1).Text = "" Then TxtGridLote(1).SetFocus: Exit Sub
    If TxtGridLote(2).Text = "" Then TxtGridLote(2).SetFocus: Exit Sub
    If TxtGridLote(3).Text = "" Then TxtGridLote(3).SetFocus: Exit Sub
    If TxtGridLote(4).Text = "" Then TxtGridLote(4).SetFocus: Exit Sub
    If TxtGridLote(5).Text = "" Then TxtGridLote(5).SetFocus: Exit Sub
   'If TxtGridLote(6).Text = "" Then TxtGridLote(6).SetFocus: Exit Sub
    If TxtGridLote(7).Text = "" Then TxtGridLote(7).SetFocus: Exit Sub
    '---------------- GRAVAR -----------------
    SQL = "DELETE ContLancamentoLoteTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Sequencia = " + MSqlStr(TxtGridLote(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO ContLancamentoLoteTmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "TipoMovimento" + ", " + Chr(13)
        SQL = SQL + "Conta" + ", " + Chr(13)
        SQL = SQL + "Valor" + ", " + Chr(13)
        SQL = SQL + "DC" + ", " + Chr(13)
        SQL = SQL + "HistoricoCodigo" + ", " + Chr(13)
        SQL = SQL + "Historico" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro.Text) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLote(0)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLote(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLote(2)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridLote(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLote(5)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLote(6)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridLote(7)) + ") " + Chr(13)
         AbreTabela.SqlSELECT (SQL)
    End If
    '---------------------------------------------------------
    DisplayLote
    '---------------------------------------------------------
    For A = 0 To 7
        TxtGridLote(A) = ""
    Next A
    TxtGridLote(0).SetFocus
End Sub
Private Sub DisplayLote()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " ContLancamentoLoteTmp.Sequencia As " + DBGridLote.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoLoteTmp.TipoMovimento As " + DBGridLote.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoLoteTmp.Conta As " + DBGridLote.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " ContPlano.Classificacao||' '||INITCAP(ContPlano.Descricao) As " + DBGridLote.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoLoteTmp.Valor As " + DBGridLote.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoLoteTmp.DC As " + DBGridLote.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoLoteTmp.HistoricoCodigo As " + DBGridLote.Columns(6).DataField + " , " + Chr(13)
    SQL = SQL + " ContLancamentoLoteTmp.Historico As " + DBGridLote.Columns(7).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  ContLancamentoLoteTmp,ContPlano" + Chr(13)
    SQL = SQL + " WHERE ContLancamentoLoteTmp.Conta = ContPlano.Redutor" + Chr(13)
    SQL = SQL + " AND   ContPlano.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " ORDER BY ContLancamentoLoteTmp.Sequencia"
    '***********************************************************
    On Error Resume Next
    TblGridContLancamentoLote.Close
    On Error GoTo 0
    TblGridContLancamentoLote.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridLote.DataSource = TblGridContLancamentoLote
    If Not (TblGridContLancamentoLote.EOF) Then TblGridContLancamentoLote.MoveLast
    '***********************************************************
    CmdLoteScroll.Min = 1
    If TblGridContLancamentoLote.RecordCount > 2 Then
       CmdLoteScroll.Max = TblGridContLancamentoLote.RecordCount
    Else
       CmdLoteScroll.Max = 2
    End If
    CmdLoteScroll.Value = CmdLoteScroll.Max
    '***********************************************************
    LblTotal = ">>>>>>>>>"
    LblVinculo = "TOTAIS :"
    '***********************************************************
    SQL = "SELECT SUM(Valor)  AS Total FROM ContLancamentoLoteTmp" + Chr(13)
    SQL = SQL + " WHERE ContLancamentoLoteTmp.DC = 'D'"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    LblCCDeb = PFormat(TblCons(0), "999.999.99#,##")
    Set TblCons = Nothing
    '***********************************************************
    SQL = "SELECT SUM(Valor)  AS Total FROM ContLancamentoLoteTmp" + Chr(13)
    SQL = SQL + " WHERE ContLancamentoLoteTmp.DC = 'C'"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    LblCCCre = PFormat(TblCons(0), "999.999.99#,##")
    Set TblCons = Nothing
    '***********************************************************
End Sub
Private Sub CmdLoteFirst_Click()
    On Error Resume Next
    If Not (TblGridContLancamentoLote.EOF) Then TblGridContLancamentoLote.MoveFirst
    CmdLoteFirst.SetFocus
'***********************************************************
    CmdLoteScroll.Min = 1
    CmdLoteScroll.Value = 1
    CmdLoteDisp
'***********************************************************
End Sub
Private Sub CmdLotePrevious_Click()
    On Error Resume Next
    If Not TblGridContLancamentoLote.BOF Then TblGridContLancamentoLote.MovePrevious
    If DBGridLote.Row < 0 Then TblGridContLancamentoLote.MoveFirst
    CmdLotePrevious.SetFocus
'***********************************************************
    If CmdLoteScroll.Value > CmdLoteScroll.Min Then CmdLoteScroll.Value = CmdLoteScroll.Value - 1
    CmdLoteDisp
'***********************************************************
End Sub
Private Sub CmdLoteNext_Click()
    On Error Resume Next
    If Not TblGridContLancamentoLote.EOF Then TblGridContLancamentoLote.MoveNext
    If DBGridLote.Row < 0 Then TblGridContLancamentoLote.MoveLast
    CmdLoteNext.SetFocus
'***********************************************************
    If CmdLoteScroll.Value > CmdLoteScroll.Min Then CmdLoteScroll.Value = CmdLoteScroll.Value + 1
    CmdLoteDisp
'***********************************************************
End Sub
Private Sub CmdLoteLast_Click()
    On Error Resume Next
    If Not (TblGridContLancamentoLote.EOF) Then TblGridContLancamentoLote.MoveLast
    CmdLoteLast.SetFocus
'***********************************************************
    CmdLoteScroll.Min = 1
    CmdLoteScroll.Value = CmdLoteScroll.Max
'***********************************************************
End Sub
Private Sub CmdLoteScroll_Scroll()
    On Error Resume Next
    If Not (TblGridContLancamentoLote.EOF) Then TblGridContLancamentoLote.MoveFirst
    For A = 1 To CmdLoteScroll.Value - 1
        If Not TblGridContLancamentoLote.EOF Then TblGridContLancamentoLote.MoveNext
    Next A
    If DBGridLote.Row < 0 Then TblGridContLancamentoLote.MoveLast
    CmdLoteDisp
End Sub
Private Sub CmdLoteDisp()
   On Error Resume Next
    ColunaLoteSel = DBGridLote.Columns(DBGridLote.SelStartCol).DataField
    CmdLote(2).ToolTipText = "Classificar por " + ColunaLoteSel
    On Error Resume Next
    For A = 0 To 7
        TxtGridLote(A) = DBGridLote.Columns(A)
    Next A
End Sub
Private Sub DBGridLote_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaLoteSel = DBGridLote.Columns(DBGridLote.SelStartCol).DataField
    CmdLote(2).ToolTipText = "Classificar por " + ColunaLoteSel
    On Error Resume Next
    For A = 0 To 7
        TxtGridLote(A) = DBGridLote.Columns(A)
    Next A
    TxtGridLote(0).SetFocus
End Sub
Private Sub TxtGridLote_GotFocus(Index As Integer)
    If Index = 0 Then
        TxtGridLote(0).ToolTipText = "Sequencial automático - Branquear para sair"
        If (TxtGridLote(Index).Text = "" Or Val(TxtGridLote(Index).Text) = 0) Then
            SQL = "SELECT Max(Sequencia) FROM ContLancamentoLoteTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons(0)) Then
                Sequencial = 1
            Else
                Sequencial = TblCons(0) + 1
            End If
            Set TblCons = Nothing
            TxtGridLote(0) = MFormat(Sequencial, "####")
            '----------------------------------------------------------------------------------
            SQL = "SELECT Max(Sequencia) FROM ContLancamentoLoteTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblCons(0))) Then
                If Sequencia < TblCons(0) + 1 Then
                    Sequencia = TblCons(0) + 1
                    TxtGridLote(0) = MFormat(Sequencial, "####")
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
    '----------------------------------------------------------------------------------
    If Index = 1 Or Index = 2 Then
        MensStatusBar "[F1]-Grid"
    End If
    '---------------------------------------------------------
    TxtGridLote(Index).SelStart = 0
    TxtGridLote(Index).SelLength = Len(TxtGridLote(Index).Text)
    TxtGridLote(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridLote(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollLote.Value = ScrollPosicao
    FraLoteNavega.Left = -ScrollLote.Value
End Sub
Private Sub TxtGridLote_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 1 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridLote(Index).Text = ""
            FocoPoint = True
            Set Foco = Me.TxtGridLote(Index)
            FrmGridCadTipoMovimento.Show
        End If
    End If
    If Index = 2 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridLote(Index).Text = ""
            FocoPoint = True
            Set Foco = Me.TxtGridLote(Index)
            FrmGridContPlano.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridLote_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridLote(0).Text = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 7 Then
            CmdLote(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 1 Then
       If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
    If Index = 2 Then
       If KeyAscii = Asc("-") Then Exit Sub
       If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
    If Index = 4 Then
       If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
       If KeyAscii = Asc(",") Then Exit Sub
       If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
    If Index = 5 Then
       If Not (KeyAscii = Asc("D") Or KeyAscii = Asc("C")) Then
          KeyAscii = 0
          Exit Sub
       End If
    End If
End Sub
Private Sub TxtGridLote_LostFocus(Index As Integer)
    Dim Masc(7) As String
    Masc(0) = "####"                    'Sequencia
    Masc(1) = "###"                     'TipoMovimento
    Masc(2) = "#####-#"                 'Conta
    Masc(3) = ""                        'Descricao
    Masc(4) = "99999999#,##"            'Valor
    Masc(5) = ""                        'DC
    Masc(6) = ""                        'HistoricoCodigo
    Masc(7) = ""                        'Historico
    TxtGridLote(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridLote(0).Text = "" And FocoPoint = False Then
        For A = 0 To 7
            TxtGridLote(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridLote(Index).Text) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridLote(Index): Mascara: TxtGridLote(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " ContLancamentoLoteTmp.Sequencia As " + DBGridLote.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoLoteTmp.TipoMovimento As " + DBGridLote.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoLoteTmp.Conta As " + DBGridLote.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " ContPlano.Classificacao||' '||INITCAP(ContPlano.Descricao) As " + DBGridLote.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoLoteTmp.Valor As " + DBGridLote.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoLoteTmp.DC As " + DBGridLote.Columns(5).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoLoteTmp.HistoricoCodigo As " + DBGridLote.Columns(6).DataField + " , " + Chr(13)
            SQL = SQL + " ContLancamentoLoteTmp.Historico As " + DBGridLote.Columns(7).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  ContLancamentoLoteTmp,ContPlano" + Chr(13)
            SQL = SQL + " WHERE ContLancamentoLoteTmp.Conta = ContPlano.Redutor" + Chr(13)
            SQL = SQL + " AND   ContPlano.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   ContLancamentoLoteTmp.Sequencia = " + MSqlStr(TxtGridLote(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 7
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridLote(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridLote(A): Mascara: TxtGridLote(A) = MascRet
                        End If
                    Else
                        TxtGridLote(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
        If Index = 1 Then
           SQL = "SELECT Nome FROM CadTipoMovimento " + Chr(13)
           SQL = SQL + "WHERE Codigo = " + MSqlStr(TxtGridLote(Index)) + Chr(13)
           Set TblCons = AbreTabela.SqlSELECT(SQL)
           If Not (TblCons.EOF) Then
                SQL = "SELECT TipoMovimento FROM ContLancamentoLoteTmp " + Chr(13)
                SQL = SQL + "WHERE Sequencia = " + MSqlStr(PFormat(TxtGridLote(0) - 1, "####"))
                Set TblConsTpAnt = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsTpAnt.EOF) Then
                   TpAnt = TblConsTpAnt("TipoMovimento")
                End If
                Set TblConsTpAnt = Nothing
                If TpAnt <> TxtGridLote(Index) Then
                    MsgBox TblCons("Nome"), vbInformation, "Atenção"
                End If
            Else
                MsgBox "Não Cadastrado", vbInformation, "Atenção"
                TxtGridLote(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            End If
            Set TblCons = Nothing
        End If
        If Index = 2 Then
            SQL = "SELECT Elementar,Descricao,Classificacao FROM ContPlano " + Chr(13)
            SQL = SQL + "WHERE Redutor = " + MSqlStr(TxtGridLote(Index)) + Chr(13)
            SQL = SQL + "AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                 MsgBox "Não Cadastrado", vbInformation, "Atenção"
                 TxtGridLote(Index).SetFocus
                 Set TblCons = Nothing
                 Exit Sub
            Else
                TxtGridLote(Index + 1) = TblCons("Classificacao") + " " + MMsn(TblCons("Descricao"), 1)
                If TblCons("Elementar") <> "E" Then
                    MsgBox "Não é Conta Analítica", vbInformation, "Atenção"
                    TxtGridLote(Index).SetFocus
                    Set TblCons = Nothing
                    Exit Sub
                End If
                Set TblCons = Nothing
            End If
        End If
        If Index = 6 Then
            If Len(TxtGridLote(Index)) <> 0 Then
                MascTip = "####": MascCpo = TxtGridLote(Index): Mascara: TxtGridLote(Index) = MascRet
                If Val(TxtGridLote(Index)) = 0 Then Exit Sub
                SQL = "SELECT * FROM ContHistorico WHERE CODIGO = " + MSqlStr(TxtGridLote(Index))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                    If TxtGridLote(Index + 1) = "" Then
                        TxtGridLote(Index + 1) = TblCons("Descricao")
                    End If
                Else
                    TxtGridLote(Index + 1) = ""
                    If TxtGridLote(Index) <> "" Then
                        MsgBox "Historico Não Cadastrado", vbExclamation, "Atenção"
                        TxtGridLote(Index).SetFocus
                    End If
                End If
                Set TblCons = Nothing
            End If
        End If
        If Index = 7 Then
            MontarHistoricoLote
        End If
    End If
End Sub
Private Sub MontarHistoricoLote()
    If InStr(TxtGridLote(7), "*") = 0 Then Exit Sub
    Historico = TxtGridLote(7)
10
    For A = 1 To Len(Historico)
        If Mid(Historico, A, 1) = "*" Then
            Cpo = UCase(InputBox(Left(Historico, A - 1), "FAVOR COMPLETAR O HISTÓRICO ...", "", MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
            Historico = Left(Historico, A - 1) + Cpo + Mid(Historico, A + 1)
            TxtGridLote(7) = Historico
            GoTo 10
        End If
    Next A
End Sub
Private Sub BloqueioContabil()
    If TabelaExiste("VI_SL_SUPERUS") Then
        '************************************************************************************************************************
        SQL = "SELECT * From ContFechaSuperus" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYYYY")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            MsgBox "Período Contábil Encerrado {Bloqueado}" & Chr(13) & "Somente Consulta Disponível.", vbInformation, "Mensagem..."
            BloqueioOk = True
            Set TblCons = Nothing
            Exit Sub
        End If
        '************************************************************************************************************************
    End If
End Sub
Private Sub CCusto00000()
    '****************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************
    SQL = "DELETE ContLancamentoCCusto" + Chr(13)
    SQL = SQL + " WHERE CCusto = " + MSqlStr("00000") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************
    SQL = "DELETE ContPlanoSaldoCC" + Chr(13)
    SQL = SQL + " WHERE CCusto = " + MSqlStr("00000") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************
End Sub
Private Sub Command1a_Click()
      Arq = "F:\Base" + Format(TblWorkEmp("Data"), "MM") + ".txt"
      Open Arq For Input As #1
      While Not (EOF(1))
        Line Input #1, Linha
        WW = UCase(MRight(Linha, "VALUES(") + ",")
        WW = Replace(WW, Chr(9), " ")
        Data = Replace((Replace(MOcor_Busca(WW, 1, ","), "TO_DATE(", "")), "'", "")
        Debito = Trim(Replace(MOcor_Busca(WW, 3, ","), "'", ""))
        Credito = Trim(Replace(MOcor_Busca(WW, 4, ","), "'", ""))
        Valor = MVal(MOcor_Busca(WW, 5, ","))
        Historico = MOcor_Busca(WW, 6, ",")
        Historico = Replace(Historico, "TRIM('     ", "")
        Historico = Trim(Replace(Historico, "'));", ""))
        '****************************************************************************************************************************
        Opcao = "I"
        TxtRegistro = PSqlRegSeq("ContLancamento", TblWorkEmp("Empresa"), True)
        TxtData = Data
        TxtLote = "000000"
        TxtOrigem = TblWorkEmp("Empresa")
        '****************************************************************************************************************************
        If Debito <> "" Then
            SQL = "SELECT Redutor" + Chr(13)
            SQL = SQL + " FROM  ContPlano" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Sequencial= " + MSqlStr(Debito) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TxtDebite = TblCons("Redutor")
            Else
                TxtDebite = "00000-0"
            End If
            Set TblCons = Nothing
        Else
            TxtDebite = "00000-0"
        End If
        '****************************************************************************************************************************
        If Credito <> "" Then
            SQL = "SELECT Redutor" + Chr(13)
            SQL = SQL + " FROM  ContPlano" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Sequencial= " + MSqlStr(Credito) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TxtCredite = TblCons("Redutor")
            Else
                TxtCredite = "00000-0"
            End If
            Set TblCons = Nothing
        Else
            TxtCredite = "00000-0"
        End If
        '****************************************************************************************************************************
        TxtTipoMovimento = "000"
        TxtSigla = "000"
        TxtHistoricoCodigo = "000"
        TxtHistorico = Historico
        TxtValor = PFormat(Valor, "999999999999#,##")
        TxtEfetivado = ""
        TxtVinculado = ""
        TxtRateio = ""
        '****************************************************************************************************************************
        TxtCCDebite = "000" + TblWorkEmp("Empresa")
        TxtCCCredite = "000" + TblWorkEmp("Empresa")
        '****************************************************************************************************************************
        DoEvents
        '****************************************************************************************************************************
        Gravar_Tabela
        '****************************************************************************************************************************
      Wend
      Close
      End
End Sub
Private Sub Command1_Click()
    Arq = "F:\0821.TXT"
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, Linha
        Linha = Replace(Linha, "'", "´")
        Data = Trim(Left(Linha, 10))
        If CDate(Data) >= "30/09/2021" And CDate(Data) <= "30/09/2021" Then
            Conta = Trim(Mid(Linha, 41, 14))
            Valor = MVal(Mid(Linha, 80, 20))
            DC = Mid(Linha, 102, 1)
            HS = Trim(Mid(Linha, 158))
            '*************************************************************************************************************************
            Opcao = "I"
            TxtRegistro = PSqlRegSeq("ContLancamento", TblWorkEmp("Empresa"), True)
            TxtData = Data
            TxtLote = "000000"
            TxtOrigem = TblWorkEmp("Empresa")
            '*************************************************************************************************************************
            SQL = "SELECT Redutor" + Chr(13)
            SQL = SQL + " FROM  ContPlano" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Sequencial= " + MSqlStr(Conta) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                If DC = "D" Then
                    TxtDebite = TblCons("Redutor")
                    TxtCredite = "00000-0"
                Else
                    TxtCredite = TblCons("Redutor")
                    TxtDebite = "00000-0"
                End If
                '*********************************************************************************************************************
                TxtTipoMovimento = "000"
                TxtSigla = "000"
                TxtHistoricoCodigo = "000"
                TxtHistorico = HS
                TxtValor = PFormat(Valor, "999999999999#,##")
                TxtEfetivado = ""
                TxtVinculado = ""
                TxtRateio = ""
                '*********************************************************************************************************************
                TxtCCDebite = "000" + TblWorkEmp("Empresa")
                TxtCCCredite = "000" + TblWorkEmp("Empresa")
                '*********************************************************************************************************************
                DoEvents
                '*********************************************************************************************************************
                Gravar_Tabela
                '*********************************************************************************************************************
            End If
        End If
    Wend
    Close
    End
End Sub
Private Sub Importar()
    '****************************************************************************************************************************
    Desativa_Botao
    '****************************************************************************************************************************
    FraPrincipal.Visible = False
   '****************************************************************************************************************************
    On Error GoTo 1000
    '****************************************************************************************************************************
    TipArq = "CSV"
    '****************************************************************************************************************************
    CdlAbrir.InitDir = GetSetting(appname:=App.Title, Section:="ArqXml", Key:=TipArq, Default:="F:\")
    CdlAbrir.Filter = "Arquivos CSV (*." + TipArq + ") | " + "*." + TipArq + ""
    CdlAbrir.FileName = ""
    CdlAbrir.ShowOpen
    '****************************************************************************************************************************
    NomArq = CdlAbrir.FileName
    For A = Len(NomArq) To 1 Step -1
        If Mid(NomArq, A, 1) = "\" Then Exit For
    Next A
    SaveSetting appname:=App.Title, Section:="ArqXml", Key:=TipArq, setting:=Left(NomArq, A)
    '****************************************************************************************************************************
    If Len(NomArq) = 0 Then
        FraPrincipal.Visible = True
        Ativa_Botao
        Exit Sub
    End If
    '****************************************************************************************************************************
    Barra = 0
    For A = Len(NomArq) To 1 Step -1
        If Mid(NomArq, A, 1) = "\" Then
            Barra = Barra + 1
            If Barra = 2 Then
                ArqDes = Right(NomArq, Len(NomArq) - A)
                ArqDes = Mid(Left(ArqDes, Len(ArqDes) - 4), 5)
                Exit For
            End If
        End If
    Next A
    NomArq = UCase(NomArq)
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    Lote = "888888"
    '****************************************************************************************************************************
    Sigla = "FPG"
    '****************************************************************************************************************************
100
    '****************************************************************************************************************************
    Origem = UCase(InputBox("INFORME A EMPRESA ORIGEM ", "ATENÇÃO ! ! !", "", MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
    Origem = PFormat(Origem, "##")
    If MVal(Origem) = 0 Then Exit Sub
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Arq = MRight(NomArq, "\")
    Open NomArq For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        Data = MOcor_Busca(WW, 1, ";")
        Debite = Right(MOcor_Busca(WW, 7, ";"), 7)
        Credite = Right(MOcor_Busca(WW, 8, ";"), 7)
        Historico = MChrDos(MOcor_Busca(WW, 4, ";"))
        Valor = MVal(Replace(MOcor_Busca(WW, 9, ";"), "R$", ""))
        '****************************************************************************************************************************
        Me.Caption = "ANALISANDO LANÇAMENTO : " + Data + " " + Debite + " " + Credite + "  " + CStr(Valor)
        '****************************************************************************************************************************
        Ms = ""
        If Valor <> 0 And Data <> "" Then
            If CDate(Data) >= MDataPri(TblWorkEmp("Data")) And CDate(Data) <= MDataUlt(TblWorkEmp("Data")) Then
                SQL = " SELECT Redutor FROM ContPlano " + Chr(13)
                SQL = SQL + " WHERE Redutor = " + MSqlStr(Debite) + Chr(13)
                SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Elementar = 'E'"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                   Set TblCons = Nothing
                   Ms = "DEBITE NÃO CADASTRADO"
                   GoTo 500
                End If
                Set TblCons = Nothing
                '****************************************************************************************************************************
                SQL = " SELECT Redutor FROM ContPlano " + Chr(13)
                SQL = SQL + " WHERE Redutor = " + MSqlStr(Credite) + Chr(13)
                SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Elementar = 'E'"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                   Set TblCons = Nothing
                   Ms = "CREDITE NÃO CADASTRADO"
                   GoTo 500
                End If
                Set TblCons = Nothing
                '****************************************************************************************************************************
                Registro = PSqlRegSeq("ContLancamento", TblWorkEmp("Empresa"), True)
                '****************************************************************************************************************************
                SQL = " INSERT INTO ContLancamento(" + Chr(13)
                SQL = SQL + " Empresa ," + Chr(13)
                SQL = SQL + " Registro ," + Chr(13)
                SQL = SQL + " Data ," + Chr(13)
                SQL = SQL + " Lote ," + Chr(13)
                SQL = SQL + " Debite ," + Chr(13)
                SQL = SQL + " TipoMovimento ," + Chr(13)
                SQL = SQL + " Credite ," + Chr(13)
                SQL = SQL + " HistoricoCodigo ," + Chr(13)
                SQL = SQL + " Historico ," + Chr(13)
                SQL = SQL + " Vinculado ," + Chr(13)
                SQL = SQL + " Origem ," + Chr(13)
                SQL = SQL + " Sigla ," + Chr(13)
                SQL = SQL + " Valor )" + Chr(13)
                SQL = SQL + " VALUES(" + Chr(13)
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
                SQL = SQL + MSqlStr(Registro) + " ," + Chr(13)
                SQL = SQL + MSqlDat(Data) + " ," + Chr(13)
                SQL = SQL + MSqlStr(Lote) + " ," + Chr(13)
                SQL = SQL + MSqlStr(Debite) + " ," + Chr(13)
                SQL = SQL + " '000' ," + Chr(13)
                SQL = SQL + MSqlStr(Credite) + " ," + Chr(13)
                SQL = SQL + " '0000' ," + Chr(13)
                SQL = SQL + MSqlStr(Historico) + " ," + Chr(13)
                SQL = SQL + MSqlStr("0") + " ," + Chr(13)
                SQL = SQL + MSqlStr(Origem) + " ," + Chr(13)
                SQL = SQL + MSqlStr(Sigla) + " ," + Chr(13)
                SQL = SQL + MSqlNum(Valor) + " )" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************************
                Ms = " IMPORTADO REGISTRO :" + Registro + " LOTE :" + Lote
                GoTo 500
           Else
                Ms = "FORA DO PERIODO " + Format(TblWorkEmp("Data"), "MM/YYYY")
                GoTo 500
           End If
        Else
           Ms = "VALOR ZERADO"
           GoTo 500
        End If
500
    Wend
    Close
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    MsgBox "FAVOR PASSAR O AJUSTE ...", vbExclamation, "ATENÇÃO !!!"
    '****************************************************************************************************************************
    FrmContAjuste.Show
    '****************************************************************************************************************************
    Unload Me
    '****************************************************************************************************************************
    Exit Sub
    '****************************************************************************************************************************
    FraPrincipal.Visible = True
    '****************************************************************************************************************************
1000
    FraPrincipal.Visible = True
    '****************************************************************************************************************************
    Ativa_Botao
    '****************************************************************************************************************************
    Exit Sub
    '****************************************************************************************************************************
End Sub
Private Sub ImportarTxt()
    '****************************************************************************************************************************
    Desativa_Botao
    '****************************************************************************************************************************
    FraPrincipal.Visible = False
    '****************************************************************************************************************************
    Lote = "888888"
    '****************************************************************************************************************************
    Sigla = "ABE"
    '****************************************************************************************************************************
100
    '****************************************************************************************************************************
    Origem = UCase(InputBox("INFORME A EMPRESA ORIGEM ", "ATENÇÃO ! ! !", "", MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
    Origem = PFormat(Origem, "##")
    If MVal(Origem) = 0 Then Exit Sub
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Arq = "D:\SALDO.TXT"
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        Redutor = Trim(Mid(WW, 1, 40))
        Valor = MVal(Trim(Mid(WW, 41)))
        Data = TblWorkEmp("Data")
        Data = Format(Data, "dd/mm/yyyy")
        If Valor > 0 Then
           Debite = Redutor
           Credite = "00000-0"
        Else
           Debite = "00000-0"
           Credite = Redutor
        End If
        Valor = Abs(Valor)
        Historico = "BALANÇO DE ABERTURA"
        '****************************************************************************************************************************
        Me.Caption = "ANALISANDO LANÇAMENTO : " + Format(Data, "dd/mm/yyyy") + " " + Debite + " " + Credite + "  " + CStr(Valor)
        '****************************************************************************************************************************
        Ms = ""
        If Valor <> 0 And Data <> "" Then
            If CDate(Data) >= MDataPri(TblWorkEmp("Data")) And CDate(Data) <= MDataUlt(TblWorkEmp("Data")) Then
                SQL = " SELECT Redutor FROM ContPlano " + Chr(13)
                SQL = SQL + " WHERE Redutor = " + MSqlStr(Debite) + Chr(13)
                SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Elementar = 'E'"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                   Set TblCons = Nothing
                   Ms = "DEBITE NÃO CADASTRADO"
                   GoTo 500
                End If
                Set TblCons = Nothing
                '****************************************************************************************************************************
                SQL = " SELECT Redutor FROM ContPlano " + Chr(13)
                SQL = SQL + " WHERE Redutor = " + MSqlStr(Credite) + Chr(13)
                SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Elementar = 'E'"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                   Set TblCons = Nothing
                   Ms = "CREDITE NÃO CADASTRADO"
                   GoTo 500
                End If
                Set TblCons = Nothing
                '****************************************************************************************************************************
                Registro = PSqlRegSeq("ContLancamento", TblWorkEmp("Empresa"), True)
                '****************************************************************************************************************************
                SQL = " INSERT INTO ContLancamento(" + Chr(13)
                SQL = SQL + " Empresa ," + Chr(13)
                SQL = SQL + " Registro ," + Chr(13)
                SQL = SQL + " Data ," + Chr(13)
                SQL = SQL + " Lote ," + Chr(13)
                SQL = SQL + " Debite ," + Chr(13)
                SQL = SQL + " TipoMovimento ," + Chr(13)
                SQL = SQL + " Credite ," + Chr(13)
                SQL = SQL + " HistoricoCodigo ," + Chr(13)
                SQL = SQL + " Historico ," + Chr(13)
                SQL = SQL + " Vinculado ," + Chr(13)
                SQL = SQL + " Origem ," + Chr(13)
                SQL = SQL + " Sigla ," + Chr(13)
                SQL = SQL + " Valor )" + Chr(13)
                SQL = SQL + " VALUES(" + Chr(13)
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
                SQL = SQL + MSqlStr(Registro) + " ," + Chr(13)
                SQL = SQL + MSqlDat(Data) + " ," + Chr(13)
                SQL = SQL + MSqlStr(Lote) + " ," + Chr(13)
                SQL = SQL + MSqlStr(Debite) + " ," + Chr(13)
                SQL = SQL + " '000' ," + Chr(13)
                SQL = SQL + MSqlStr(Credite) + " ," + Chr(13)
                SQL = SQL + " '0000' ," + Chr(13)
                SQL = SQL + MSqlStr(Historico) + " ," + Chr(13)
                SQL = SQL + MSqlStr("0") + " ," + Chr(13)
                SQL = SQL + MSqlStr(Origem) + " ," + Chr(13)
                SQL = SQL + MSqlStr(Sigla) + " ," + Chr(13)
                SQL = SQL + MSqlNum(Valor) + " )" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************************
                Ms = " IMPORTADO REGISTRO :" + Registro + " LOTE :" + Lote
                GoTo 500
           Else
                Ms = "FORA DO PERIODO " + Format(TblWorkEmp("Data"), "MM/YYYY")
                GoTo 500
           End If
        Else
           Ms = "VALOR ZERADO"
           GoTo 500
        End If
500
    Wend
    Close
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    MsgBox "FAVOR PASSAR O AJUSTE ...", vbExclamation, "ATENÇÃO !!!"
    '****************************************************************************************************************************
    FrmContAjuste.Show
    '****************************************************************************************************************************
    Unload Me
    '****************************************************************************************************************************
    Exit Sub
    '****************************************************************************************************************************
    FraPrincipal.Visible = True
    '****************************************************************************************************************************
1000
    FraPrincipal.Visible = True
    '****************************************************************************************************************************
    Ativa_Botao
    '****************************************************************************************************************************
    Exit Sub
    '****************************************************************************************************************************
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
    CCusto00000
    '****************************************************************************************************************************
    ServerOk = ""
    Set TblContLancamentoNavega = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) AS Ok" + Chr(13)
    SQL = SQL + " FROM  ContLancamentoAlterado" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".LancamentoContabil"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If TblCons("OK") <> 0 Then
        MDIForm1.CmdContAjuste.Picture = MDIForm1.ImgNao
    End If
    Set TblCons = Nothing
    Limpa_Campos
    '****************************************************************************************************************************
    If AjusteAutomatico = True And AjusteAutomaticoContabil = True Then FrmContAjuste.Show
    '****************************************************************************************************************************
    SQL = " UPDATE ContLancamento SET" + Chr(13)
    SQL = SQL + " Vinculado = SUBSTR(LOTE,1,1)" + Chr(13)
    SQL = SQL + " WHERE NVL(Vinculado,'X') <>  SUBSTR(LOTE,1,1)"
    AbreTabela.SqlSELECT (SQL)
        
End Sub




