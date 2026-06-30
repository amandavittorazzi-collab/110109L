VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmCadDestinatario 
   AutoRedraw      =   -1  'True
   Caption         =   "Cadastro de Destinatários"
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
   Icon            =   "FrmCadDestinatario.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FraPrincipal 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   7.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5895
      Left            =   60
      TabIndex        =   0
      Top             =   360
      Width           =   11355
      Begin VB.Frame FraEndEntrega 
         Height          =   3885
         Left            =   8970
         TabIndex        =   101
         Tag             =   "TabSize"
         Top             =   510
         Width           =   11235
         Begin VB.Frame FraEntregaPrincipal 
            Caption         =   "FraEntregaPrincipal"
            Height          =   3105
            Left            =   500
            TabIndex        =   102
            Top             =   500
            Width           =   10500
            Begin VB.Frame FraEntrega 
               Caption         =   "FraEntrega"
               Height          =   2800
               Left            =   100
               TabIndex        =   103
               Top             =   150
               Width           =   10300
               Begin VB.CommandButton CmdEntregaLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmCadDestinatario.frx":030A
                  Style           =   1  'Graphical
                  TabIndex        =   123
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdEntregaNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmCadDestinatario.frx":0BD4
                  Style           =   1  'Graphical
                  TabIndex        =   122
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdEntregaPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmCadDestinatario.frx":149E
                  Style           =   1  'Graphical
                  TabIndex        =   121
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdEntregaFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmCadDestinatario.frx":1D68
                  Style           =   1  'Graphical
                  TabIndex        =   120
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.Frame FraEntregaBase 
                  Caption         =   "FraEntregaBase"
                  Height          =   2100
                  Left            =   680
                  TabIndex        =   110
                  Top             =   120
                  Width           =   9500
                  Begin VB.Frame FraEntregaDados 
                     Caption         =   "                                                                                           FraEntregaDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   113
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridEntrega 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        TabIndex        =   114
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridEntrega 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   645
                        TabIndex        =   115
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridEntrega 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   930
                        Locked          =   -1  'True
                        TabIndex        =   116
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridEntrega 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   1215
                        TabIndex        =   117
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridEntrega 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   4
                        Left            =   1500
                        TabIndex        =   118
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridEntrega 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   5
                        Left            =   1785
                        TabIndex        =   119
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                  End
                  Begin VB.Frame FraEntregaNavega 
                     Caption         =   "FraEntregaNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   111
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridEntrega 
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   112
                        Tag             =   "Grid"
                        Top             =   250
                        Width           =   16000
                        _ExtentX        =   28231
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
                           DataField       =   "Cepentr"
                           Caption         =   "Cep"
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
                           Caption         =   "Cidade-UF"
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
                           DataField       =   "Enderecoentr"
                           Caption         =   "Endereço"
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
                           DataField       =   "Numeroentr"
                           Caption         =   "Numero"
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
                           DataField       =   "Bairroentr"
                           Caption         =   "Bairro"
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
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   3000,189
                           EndProperty
                           BeginProperty Column03 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   3000,189
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   615,118
                           EndProperty
                           BeginProperty Column05 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1995,024
                           EndProperty
                        EndProperty
                     End
                  End
               End
               Begin VB.Frame FraEntregaBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   104
                  Top             =   2300
                  Width           =   1300
                  Begin Threed.SSCommand CmdEntrega 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   105
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmCadDestinatario.frx":2632
                  End
                  Begin Threed.SSCommand CmdEntrega 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   106
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmCadDestinatario.frx":294C
                  End
                  Begin Threed.SSCommand CmdEntrega 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   107
                     ToolTipText     =   "Classificar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmCadDestinatario.frx":2AA6
                  End
                  Begin Threed.SSCommand CmdEntrega 
                     Height          =   300
                     Index           =   3
                     Left            =   900
                     TabIndex        =   108
                     ToolTipText     =   "Gravar e Jogar como Ultimo Endereço "
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     Caption         =   "="
                     ForeColor       =   49152
                     BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                        Name            =   "Arial"
                        Size            =   20.25
                        Charset         =   0
                        Weight          =   700
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     BevelWidth      =   0
                     Picture         =   "FrmCadDestinatario.frx":3040
                  End
               End
               Begin VB.HScrollBar ScrollEntrega 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2700
                  Max             =   6010
                  SmallChange     =   600
                  TabIndex        =   109
                  Top             =   2340
                  Width           =   7400
               End
               Begin MSComctlLib.Slider CmdEntregaScroll 
                  Height          =   1335
                  Left            =   450
                  TabIndex        =   124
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
         Begin VB.Label LblEndEntrega 
            Alignment       =   2  'Center
            BackColor       =   &H00FF0000&
            Caption         =   "DIVERSOS ENDEREÇOS DE ENTREGA"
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
            Left            =   500
            TabIndex        =   100
            Top             =   270
            Width           =   10500
         End
      End
      Begin VB.CommandButton CmdEndEntrega 
         Caption         =   "+"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   780
         TabIndex        =   39
         ToolTipText     =   "Demais Endereços de Entrega"
         Top             =   2850
         Width           =   225
      End
      Begin Threed.SSFrame SSFrame4 
         Height          =   795
         Left            =   7500
         TabIndex        =   58
         Top             =   510
         Width           =   3850
         _Version        =   65536
         _ExtentX        =   6791
         _ExtentY        =   1402
         _StockProps     =   14
         Caption         =   "Crédito"
         ForeColor       =   32768
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   1
         Begin VB.TextBox TxtCredito 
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
            ForeColor       =   &H00008000&
            Height          =   285
            Left            =   510
            TabIndex        =   62
            Top             =   420
            Width           =   1245
         End
         Begin VB.Label LblSaldoRede 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000005&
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
            ForeColor       =   &H000000C0&
            Height          =   285
            Left            =   2280
            TabIndex        =   64
            Top             =   420
            Width           =   1500
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Rede:"
            ForeColor       =   &H000000C0&
            Height          =   210
            Left            =   1785
            TabIndex        =   63
            Top             =   450
            Width           =   420
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Saldo:"
            ForeColor       =   &H000000C0&
            Height          =   210
            Left            =   1785
            TabIndex        =   59
            Top             =   150
            Width           =   450
         End
         Begin VB.Label LblSaldo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000005&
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
            ForeColor       =   &H000000C0&
            Height          =   285
            Left            =   2280
            TabIndex        =   60
            Top             =   120
            Width           =   1500
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Limite:"
            ForeColor       =   &H00008000&
            Height          =   210
            Left            =   30
            TabIndex        =   61
            Top             =   450
            Width           =   450
         End
      End
      Begin VB.ListBox ListaAssociadoGeral 
         Height          =   1110
         Left            =   6180
         TabIndex        =   56
         Top             =   3800
         Visible         =   0   'False
         Width           =   5100
      End
      Begin VB.ListBox ListaAssociado 
         Height          =   1110
         Left            =   990
         TabIndex        =   55
         Top             =   3800
         Visible         =   0   'False
         Width           =   5300
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2370
         MaxLength       =   2
         TabIndex        =   4
         Top             =   195
         Width           =   450
      End
      Begin Threed.SSFrame SSFrame3 
         Height          =   525
         Left            =   7500
         TabIndex        =   72
         Top             =   2370
         Width           =   3850
         _Version        =   65536
         _ExtentX        =   6791
         _ExtentY        =   926
         _StockProps     =   14
         Caption         =   "          Cadastro             Renovação   Rating"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.TextBox TxtRating 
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
            ForeColor       =   &H00000080&
            Height          =   285
            Left            =   2955
            MaxLength       =   1
            TabIndex        =   75
            ToolTipText     =   "Classificação Fornecida por Terceiros : ACI-Serasa-Sci/Equifax"
            Top             =   210
            Width           =   315
         End
         Begin VB.TextBox TxtRenovado 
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
            Height          =   285
            Left            =   1755
            MaxLength       =   10
            TabIndex        =   74
            Top             =   210
            Width           =   1100
         End
         Begin VB.TextBox TxtCadastro 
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
            Height          =   285
            Left            =   300
            MaxLength       =   10
            TabIndex        =   73
            Top             =   210
            Width           =   1100
         End
      End
      Begin Threed.SSFrame SSFrame2 
         Height          =   1035
         Left            =   7500
         TabIndex        =   65
         Top             =   1350
         Width           =   3850
         _Version        =   65536
         _ExtentX        =   6791
         _ExtentY        =   1826
         _StockProps     =   14
         Caption         =   "Fones"
         ForeColor       =   128
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   2
         Font3D          =   1
         Begin VB.TextBox TxtFax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2100
            MaxLength       =   15
            TabIndex        =   71
            Top             =   690
            Width           =   1700
         End
         Begin VB.TextBox TxtCelular 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   180
            MaxLength       =   15
            TabIndex        =   69
            Top             =   690
            Width           =   1700
         End
         Begin VB.TextBox TxtFone2 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2100
            MaxLength       =   15
            TabIndex        =   67
            Top             =   210
            Width           =   1700
         End
         Begin VB.TextBox TxtFone1 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   180
            MaxLength       =   15
            TabIndex        =   66
            Top             =   210
            Width           =   1700
         End
         Begin VB.Label LblFax 
            AutoSize        =   -1  'True
            Caption         =   "Fa&x :"
            Height          =   210
            Left            =   1800
            TabIndex        =   70
            Top             =   510
            Width           =   360
         End
         Begin VB.Label LblCelular 
            AutoSize        =   -1  'True
            Caption         =   "&Celular:"
            Height          =   210
            Left            =   210
            TabIndex        =   68
            Top             =   510
            Width           =   540
         End
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   990
         MaxLength       =   7
         TabIndex        =   2
         Top             =   195
         Width           =   830
      End
      Begin VB.TextBox TxtNome 
         Height          =   285
         Left            =   4800
         MaxLength       =   30
         TabIndex        =   8
         Top             =   180
         Width           =   3303
      End
      Begin VB.TextBox TxtNomeFat 
         Height          =   285
         Left            =   990
         MaxLength       =   70
         TabIndex        =   19
         Top             =   765
         Width           =   5445
      End
      Begin VB.TextBox TxtTipo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   8370
         MaxLength       =   2
         TabIndex        =   10
         Top             =   195
         Width           =   307
      End
      Begin VB.TextBox TxtCep 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   990
         MaxLength       =   8
         TabIndex        =   21
         Top             =   1065
         Width           =   949
      End
      Begin VB.TextBox TxtEndereco 
         Height          =   285
         Left            =   990
         MaxLength       =   50
         TabIndex        =   24
         Top             =   1350
         Width           =   5300
      End
      Begin VB.TextBox TxtNumero 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   6705
         MaxLength       =   6
         TabIndex        =   26
         Top             =   1365
         Width           =   735
      End
      Begin VB.TextBox TxtBairro 
         Height          =   285
         Left            =   990
         MaxLength       =   40
         TabIndex        =   28
         Top             =   1650
         Width           =   6465
      End
      Begin VB.TextBox TxtFisJur 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   990
         TabIndex        =   13
         Top             =   500
         Width           =   300
      End
      Begin VB.TextBox TxtIeRg 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   5400
         MaxLength       =   18
         TabIndex        =   17
         Top             =   480
         Width           =   2019
      End
      Begin VB.TextBox TxtCNPJCPF 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2280
         MaxLength       =   18
         TabIndex        =   15
         Top             =   480
         Width           =   2019
      End
      Begin VB.TextBox TxtEMail 
         Height          =   285
         Left            =   5670
         MaxLength       =   50
         TabIndex        =   49
         Top             =   3510
         Width           =   5600
      End
      Begin VB.TextBox TxtContaContabil 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3570
         MaxLength       =   5
         TabIndex        =   6
         Top             =   180
         Width           =   700
      End
      Begin VB.TextBox TxtCepCob 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   990
         MaxLength       =   8
         TabIndex        =   30
         Top             =   1965
         Width           =   949
      End
      Begin VB.TextBox TxtEnderecoCob 
         Height          =   285
         Left            =   990
         MaxLength       =   50
         TabIndex        =   33
         Top             =   2265
         Width           =   5300
      End
      Begin VB.TextBox TxtNumeroCob 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   6705
         MaxLength       =   6
         TabIndex        =   35
         Top             =   2265
         Width           =   735
      End
      Begin VB.TextBox TxtBairroCob 
         Height          =   285
         Left            =   990
         MaxLength       =   40
         TabIndex        =   37
         Top             =   2565
         Width           =   6465
      End
      Begin VB.TextBox TxtCepEntr 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   990
         MaxLength       =   8
         TabIndex        =   40
         Top             =   2865
         Width           =   949
      End
      Begin VB.TextBox TxtEnderecoEntr 
         Height          =   285
         Left            =   990
         MaxLength       =   50
         TabIndex        =   43
         Top             =   3165
         Width           =   5300
      End
      Begin VB.TextBox TxtNumeroEntr 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   6705
         MaxLength       =   6
         TabIndex        =   45
         Top             =   3165
         Width           =   735
      End
      Begin VB.TextBox TxtBairroEntr 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   990
         MaxLength       =   40
         TabIndex        =   47
         Top             =   3465
         Width           =   3800
      End
      Begin VB.TextBox TxtVinculo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1200
         MaxLength       =   7
         TabIndex        =   51
         Top             =   3800
         Width           =   842
      End
      Begin VB.TextBox TxtAssociado 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1200
         MaxLength       =   4
         TabIndex        =   53
         Top             =   4100
         Width           =   600
      End
      Begin VB.TextBox TxtReferencia 
         Height          =   645
         Left            =   1200
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   57
         Top             =   4400
         Width           =   5443
      End
      Begin VB.TextBox TxtObservacao 
         Height          =   945
         Left            =   6840
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   88
         Top             =   4080
         Width           =   4425
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   89
         Top             =   5160
         Width           =   10485
         _Version        =   65536
         _ExtentX        =   18494
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   240
         TabIndex        =   90
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   2
         Picture         =   "FrmCadDestinatario.frx":305C
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   91
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   2
         Picture         =   "FrmCadDestinatario.frx":37AE
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   92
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
         TabIndex        =   93
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   2
         Picture         =   "FrmCadDestinatario.frx":3F00
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   94
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   2
         Picture         =   "FrmCadDestinatario.frx":4652
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   95
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "FrmCadDestinatario.frx":4DA4
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Código"
         Height          =   195
         Left            =   5535
         TabIndex        =   96
         Top             =   5220
         Width           =   855
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   195
         Left            =   7110
         TabIndex        =   97
         Top             =   5220
         Width           =   735
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   810
         Top             =   5550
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
         Left            =   150
         Top             =   5400
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   17
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadDestinatario.frx":533E
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadDestinatario.frx":565A
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadDestinatario.frx":5976
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadDestinatario.frx":5C92
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadDestinatario.frx":656E
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadDestinatario.frx":688A
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadDestinatario.frx":6CDE
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadDestinatario.frx":7132
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadDestinatario.frx":744E
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadDestinatario.frx":776A
               Key             =   ""
            EndProperty
            BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadDestinatario.frx":7A86
               Key             =   ""
            EndProperty
            BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadDestinatario.frx":7DA2
               Key             =   ""
            EndProperty
            BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadDestinatario.frx":80BC
               Key             =   ""
            EndProperty
            BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadDestinatario.frx":8996
               Key             =   ""
            EndProperty
            BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadDestinatario.frx":B670
               Key             =   ""
            EndProperty
            BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadDestinatario.frx":BF4A
               Key             =   ""
            EndProperty
            BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadDestinatario.frx":C264
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   99
         ToolTipText     =   "Efetivar"
         Top             =   5100
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmCadDestinatario.frx":C57E
      End
      Begin Threed.SSFrame FraLimite 
         Height          =   645
         Left            =   7500
         TabIndex        =   76
         Top             =   2850
         Width           =   3855
         _Version        =   65536
         _ExtentX        =   6791
         _ExtentY        =   1147
         _StockProps     =   14
         Caption         =   "Status Limite Local Bol   Conceito    Ativo    F.Pgto"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.32
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.TextBox TxtCondicao1 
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
            Left            =   60
            MaxLength       =   2
            TabIndex        =   77
            Top             =   250
            Width           =   465
         End
         Begin VB.TextBox TxtCondicao2 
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
            Left            =   540
            MaxLength       =   2
            TabIndex        =   78
            Top             =   250
            Width           =   465
         End
         Begin VB.TextBox TxtLocal 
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
            Left            =   1020
            MaxLength       =   2
            TabIndex        =   79
            Top             =   250
            Width           =   465
         End
         Begin VB.TextBox TxtBoleto 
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
            Left            =   1530
            MaxLength       =   1
            TabIndex        =   80
            Top             =   250
            Width           =   315
         End
         Begin VB.TextBox TxtConceito 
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
            ForeColor       =   &H00008000&
            Height          =   315
            Left            =   1920
            MaxLength       =   1
            TabIndex        =   81
            ToolTipText     =   "Conceito Atual"
            Top             =   250
            Width           =   315
         End
         Begin VB.TextBox TxtAtivo 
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
            Left            =   2790
            MaxLength       =   1
            TabIndex        =   83
            Top             =   250
            Width           =   270
         End
         Begin VB.TextBox TxtConceitoAnterior 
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
            ForeColor       =   &H00800000&
            Height          =   315
            Left            =   2250
            Locked          =   -1  'True
            MaxLength       =   1
            TabIndex        =   82
            ToolTipText     =   "Conceito Anterior"
            Top             =   250
            Visible         =   0   'False
            Width           =   315
         End
         Begin VB.TextBox TxtFormaPgto 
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
            Left            =   3270
            MaxLength       =   2
            TabIndex        =   84
            Top             =   250
            Width           =   465
         End
         Begin VB.Line Line1 
            X1              =   2340
            X2              =   2370
            Y1              =   360
            Y2              =   390
         End
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "&Empr:"
         Height          =   210
         Left            =   1920
         TabIndex        =   3
         Top             =   180
         Width           =   405
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Código :"
         Height          =   210
         Left            =   105
         TabIndex        =   1
         Top             =   195
         Width           =   585
      End
      Begin VB.Label LblNome 
         AutoSize        =   -1  'True
         Caption         =   "&Nome:"
         Height          =   210
         Left            =   4320
         TabIndex        =   7
         Top             =   195
         Width           =   450
      End
      Begin VB.Label LblNomeFat 
         AutoSize        =   -1  'True
         Caption         =   "&Faturamto :"
         Height          =   210
         Left            =   105
         TabIndex        =   18
         Top             =   795
         Width           =   810
      End
      Begin VB.Label LblTipo 
         AutoSize        =   -1  'True
         Caption         =   "&Tp:"
         Height          =   210
         Left            =   8130
         TabIndex        =   9
         Top             =   195
         Width           =   225
      End
      Begin VB.Label LblTipoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   8670
         TabIndex        =   11
         Top             =   195
         Width           =   2625
      End
      Begin VB.Label LblCep 
         AutoSize        =   -1  'True
         Caption         =   "CE&P :"
         Height          =   210
         Left            =   105
         TabIndex        =   20
         Top             =   1095
         Width           =   375
      End
      Begin VB.Label LblCepDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1980
         TabIndex        =   22
         Top             =   1065
         Width           =   5445
      End
      Begin VB.Label LblEndereco 
         AutoSize        =   -1  'True
         Caption         =   "En&dereço :"
         Height          =   210
         Left            =   105
         TabIndex        =   23
         Top             =   1395
         Width           =   780
      End
      Begin VB.Label LblNumero 
         AutoSize        =   -1  'True
         Caption         =   "No.:"
         Height          =   210
         Left            =   6345
         TabIndex        =   25
         Top             =   1380
         Width           =   285
      End
      Begin VB.Label LblBairro 
         AutoSize        =   -1  'True
         Caption         =   "&Bairro :"
         Height          =   210
         Left            =   105
         TabIndex        =   27
         Top             =   1710
         Width           =   525
      End
      Begin VB.Label LblFisJur 
         AutoSize        =   -1  'True
         Caption         =   "&Fis/Jur:"
         Height          =   210
         Left            =   120
         TabIndex        =   12
         Top             =   495
         Width           =   525
      End
      Begin VB.Label LblIERG 
         AutoSize        =   -1  'True
         Caption         =   "&Insc.Estadual:"
         Height          =   210
         Left            =   4410
         TabIndex        =   16
         Top             =   495
         Width           =   1005
      End
      Begin VB.Label LblCNPJCPF 
         AutoSize        =   -1  'True
         Caption         =   "CNP&J/CPF:"
         Height          =   210
         Left            =   1380
         TabIndex        =   14
         Top             =   480
         Width           =   750
      End
      Begin VB.Label LblEMail 
         AutoSize        =   -1  'True
         Caption         =   "EMail :"
         Height          =   210
         Left            =   5130
         TabIndex        =   48
         Top             =   3510
         Width           =   450
      End
      Begin VB.Label LblContaContabil 
         AutoSize        =   -1  'True
         Caption         =   "&Contabil:"
         Height          =   210
         Left            =   2910
         TabIndex        =   5
         Top             =   210
         Width           =   615
      End
      Begin VB.Label LblCepCob 
         AutoSize        =   -1  'True
         Caption         =   "&CEP Cobr :"
         Height          =   210
         Left            =   105
         TabIndex        =   29
         Top             =   1995
         Width           =   765
      End
      Begin VB.Label LblCepCobDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1980
         TabIndex        =   31
         Top             =   1965
         Width           =   5445
      End
      Begin VB.Label LblEnderecoCob 
         AutoSize        =   -1  'True
         Caption         =   "Endere&ço:"
         Height          =   210
         Left            =   105
         TabIndex        =   32
         Top             =   2295
         Width           =   735
      End
      Begin VB.Label LblNumeroCob 
         AutoSize        =   -1  'True
         Caption         =   "No.:"
         Height          =   210
         Left            =   6345
         TabIndex        =   34
         Top             =   2265
         Width           =   285
      End
      Begin VB.Label LblBairroCob 
         AutoSize        =   -1  'True
         Caption         =   "Bairro :"
         Height          =   210
         Left            =   105
         TabIndex        =   36
         Top             =   2595
         Width           =   525
      End
      Begin VB.Label LblCepEntr 
         AutoSize        =   -1  'True
         Caption         =   "CEP Entr :"
         Height          =   210
         Left            =   105
         TabIndex        =   38
         Top             =   2895
         Width           =   705
      End
      Begin VB.Label LblCepEntrDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1980
         TabIndex        =   41
         Top             =   2865
         Width           =   5445
      End
      Begin VB.Label LblEnderecoEntr 
         AutoSize        =   -1  'True
         Caption         =   "Endereço  :"
         Height          =   210
         Left            =   105
         TabIndex        =   42
         Top             =   3195
         Width           =   825
      End
      Begin VB.Label LblNumeroEntr 
         AutoSize        =   -1  'True
         Caption         =   "No.:"
         Height          =   210
         Left            =   6345
         TabIndex        =   44
         Top             =   3165
         Width           =   285
      End
      Begin VB.Label LblBairroEntr 
         AutoSize        =   -1  'True
         Caption         =   "Bairro  :"
         Height          =   210
         Left            =   105
         TabIndex        =   46
         Top             =   3495
         Width           =   570
      End
      Begin VB.Label LblVinculo 
         AutoSize        =   -1  'True
         Caption         =   "&Vinculo :"
         Height          =   210
         Left            =   105
         TabIndex        =   50
         Top             =   3795
         Width           =   630
      End
      Begin VB.Label LblVinculoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2100
         TabIndex        =   52
         Top             =   3800
         Width           =   4560
      End
      Begin VB.Label LblVendedor 
         AutoSize        =   -1  'True
         Caption         =   "Associado :"
         Height          =   210
         Left            =   105
         TabIndex        =   85
         Top             =   4095
         Width           =   870
      End
      Begin VB.Label LblAssociadoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1845
         TabIndex        =   54
         Top             =   4080
         Width           =   4800
      End
      Begin VB.Label LblReferencia 
         AutoSize        =   -1  'True
         Caption         =   "&Contato:"
         Height          =   210
         Left            =   105
         TabIndex        =   86
         Top             =   4395
         Width           =   600
      End
      Begin VB.Label LblObservacao 
         AutoSize        =   -1  'True
         Caption         =   "Observaç&ão :"
         Height          =   210
         Left            =   6900
         TabIndex        =   87
         Top             =   3900
         Width           =   990
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   98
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
         NumButtons      =   21
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdIncluir"
            Object.ToolTipText     =   "Incluir"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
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
            Key             =   "CmdRating"
            Object.ToolTipText     =   "Importar Rating"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdFornecedor"
            Object.ToolTipText     =   "Importar Fornecedor ou Funcionário"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdCredito"
            Object.ToolTipText     =   "Crédito de Devedores"
            ImageIndex      =   13
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdReserva"
            Object.ToolTipText     =   "Reservar Códigos Para as Lojas e Sincronizar"
            ImageIndex      =   14
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdTipo"
            Object.ToolTipText     =   "Tipos de Destinatários"
            ImageIndex      =   17
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button17 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button18 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button19 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSobre"
            Object.ToolTipText     =   "Informações Operacionais"
            ImageIndex      =   16
         EndProperty
         BeginProperty Button20 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button21 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdReSize"
            Object.ToolTipText     =   "Formulário com Tecnologia Linner ReSizer"
            ImageIndex      =   15
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmCadDestinatario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblCadDestinatario As Recordset
Dim TblCadDestinatarioAux As Recordset
Dim Codigo As String
Dim Titulo As String
Dim Ass(9999) As Boolean
Dim ListaAssociadoOk As Boolean
Dim EndEntregaOk As Boolean
'************************************************** ENTREGA **********************************************************************
Dim ColunaEntregaSel As String
Dim WithEvents TblGridCadDestinatarioEntrega As Recordset
Attribute TblGridCadDestinatarioEntrega.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    '****************************************************************************************************************************
    GeraNomeTabelaDestinatario
    '****************************************************************************************************************************
    ReSizePosition Me
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    FraEndEntrega.Left = 90
    FraEndEntrega.Top = 2280
    FraEndEntrega.Visible = False
    '****************************************************************************************************************************
    Me.Show: DoEvents
    Titulo = Me.Caption
    Conceito
    
    'GeraDac
    'AJustaDac
    'TestaExistencia
    'ConverteVendedores
    'AjustarCep
    'Vinculo
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
        TxtCondicao1.ToolTipText = "FORNECEDORES:Fidelidade CLIENTES:Status Normal"
        TxtCondicao2.ToolTipText = "FORNECEDORES:Devoluções CLIENTES:Limite de Credito"
        FraLimite.Caption = "Cond Limite Local Bol   Conceito    Ativo    F.Pgto"
    End If
    '*************************************************************************************************************************************************************************************
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "00") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('00','NÃO DEFINIDO')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "01") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('01','DestinatarioES')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "02") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('02','TRANSPORTADORAS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "03") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('03','PREST.SERVIÇOS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "04") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('04','PREST.SERVIÇOS ME')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "05") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('05','SERVIÇOS PUBLICOS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "06") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('06','BANCOS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "07") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('07','IMPOSTOS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "08") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('08','SALÁRIOS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "09") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('09','CONTRIBUIÇÕES')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "10") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('10','SEGUROS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "11") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('11','PRODUTOR RURAL')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "12") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('12','ASSOCIAÇÕES/ENTIDADE')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "13") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('13','CONSUMIDOR')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "14") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('14','ALUGUEL')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "15") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('15','SERVS DE PF SEM VINC')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "16") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('16','PESSOAS FISICAS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "20") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('20','DISTRIBUIDOR/ATACADISTAS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "97") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('97','OUTRAS UF S/REDUÇÃO')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "98") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('98','MICRO EMPRESA/EPP')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadDestinatarioTipo", "Codigo", "99") = False Then SQL = " INSERT INTO CadDestinatarioTipo(Codigo,Nome) VALUES ('99','ORG.PUBLICOS EST.')": AbreTabela.SqlSELECT (SQL)
    '*************************************************************************************************************************************************************************************
    '********************************************* ENTREGA **********************************************************************
    TabelaTmp = "CadDestinatarioEntregaTmp"
    IndiceTmp = "Codigo,Sequencia"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '********************************************* ENTREGA **********************************************************************
    Set TblGridCadDestinatarioEntrega = New Recordset
    '****************************************************************************************************************************
    PosicionarGrid
    Me.Show
    Ativa_Botao
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Destinatarios"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
    ReSizeFormMouseMove Me
End Sub
Private Sub FraPrincipal_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Destinatarios"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
    ReSizeFormMouseMove Me
End Sub
Private Sub Form_Resize()
    If ReSizeTest(Me) = False Then Exit Sub
    ReSizeControl Me
    ReSizeForm Me
End Sub

Private Sub Transfere()
    On Error GoTo 1000
    Screen.MousePointer = vbHourglass
    SQL = Data1.RecordSource
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaDados.AddItem (TblCons("Codigo") + "-" + TblCons("NomeFat"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
    Set ListaDados = Null
    Unload Me
    Exit Sub
1000
    Transfer = DBGrid1.Columns(0)
    Unload Me
End Sub
Private Sub Ativa_Botao()
    Screen.MousePointer = 0
    CmdEndEntrega.Visible = False
    '****************************************************************************************************************************
    '********************************************* NOVO BOTAO *******************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + MSqlStr(UCase("CadDestinatario"))
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Botao = " + MSqlStr("11")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = " DELETE MnuBotao WHERE Programa= " + MSqlStr(UCase("CadDestinatario"))
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS OS BOTÕES" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO CADESTINATARIO  ." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox UCase(Ms), vbCritical, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + MSqlStr(UCase("CadDestinatario"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Dim Botao(20)
        Botao(1) = "Inclusão"
        Botao(2) = "Exclusão"
        Botao(3) = "Alteração"
        Botao(4) = "Verificar"
        Botao(5) = "Consultar"
        Botao(6) = "Grid de Consulta"
        Botao(7) = "Listagens"
        Botao(8) = "Rating"
        Botao(9) = "Imp.Func/Fornec"
        Botao(10) = "Crédito"
        Botao(11) = "Reserva"
        For A = 1 To 11
            SQL = " INSERT INTO MnuBotao(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Botao , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + " VALUES( " + Chr(13)
            SQL = SQL + MSqlStr(UCase("CadDestinatario")) + ", " + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + MSqlStr(MascRet) + ", " + Chr(13)
            SQL = SQL + MSqlStr(Botao(A)) + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " BotaoAcesso = " + MSqlStr(Left("XXXXXXXXXXX" + Space(20), 20))
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Programa = " + MSqlStr(UCase("CadDestinatario"))
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT BotaoAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " Programa = " + MSqlStr(UCase("CadDestinatario")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + MSqlStr(UsuarioOracle) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Mid(TblCons("BotaoAcesso"), 1, 1) <> "X" Then TlbOpcoes.Buttons(1).Visible = False
    If Mid(TblCons("BotaoAcesso"), 2, 1) <> "X" Then TlbOpcoes.Buttons(2).Visible = False
    If Mid(TblCons("BotaoAcesso"), 3, 1) <> "X" Then TlbOpcoes.Buttons(3).Visible = False
    If Mid(TblCons("BotaoAcesso"), 4, 1) <> "X" Then TlbOpcoes.Buttons(4).Visible = False
    If Mid(TblCons("BotaoAcesso"), 5, 1) <> "X" Then TlbOpcoes.Buttons(5).Visible = False
    If Mid(TblCons("BotaoAcesso"), 6, 1) <> "X" Then TlbOpcoes.Buttons(6).Visible = False
    If Mid(TblCons("BotaoAcesso"), 7, 1) <> "X" Then TlbOpcoes.Buttons(7).Visible = False
    If Mid(TblCons("BotaoAcesso"), 8, 1) <> "X" Then TlbOpcoes.Buttons(9).Visible = False
    If Mid(TblCons("BotaoAcesso"), 9, 1) <> "X" Then TlbOpcoes.Buttons(10).Visible = False
    If Mid(TblCons("BotaoAcesso"), 10, 1) <> "X" Then TlbOpcoes.Buttons(12).Visible = False
    If Mid(TblCons("BotaoAcesso"), 11, 1) <> "X" Then TlbOpcoes.Buttons(13).Visible = False
    Set TblCons = Nothing
    TlbOpcoes.Buttons(16).Visible = False
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Opcao = ""
    MensStatusBar ""
    CmdAtualizar.Visible = False
    '****************************************************************************************************************************
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(5).Enabled = True
    TlbOpcoes.Buttons(6).Enabled = True
    TlbOpcoes.Buttons(7).Enabled = True
    TlbOpcoes.Buttons(9).Enabled = True
    TlbOpcoes.Buttons(10).Enabled = True
    TlbOpcoes.Buttons(12).Enabled = True
    TlbOpcoes.Buttons(13).Enabled = True
    TlbOpcoes.Buttons(15).Enabled = True
    TlbOpcoes.Buttons(16).Enabled = True
    TlbOpcoes.Buttons(17).Enabled = True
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
    TlbOpcoes.Buttons(10).Enabled = False
    TlbOpcoes.Buttons(11).Enabled = False
    TlbOpcoes.Buttons(12).Enabled = False
    TlbOpcoes.Buttons(13).Enabled = False
    TlbOpcoes.Buttons(14).Enabled = False
    TlbOpcoes.Buttons(15).Enabled = False
    TlbOpcoes.Buttons(16).Enabled = False
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    Screen.MousePointer = 0
    TxtCodigo.Enabled = True
    '****************************************************************************************************************************
    TxtCredito.Enabled = True
    If Opcao = "R" Then Exit Sub
    '****************************************************************************************************************************
    TxtConceitoAnterior.Enabled = True
    TxtNome.Enabled = True
    TxtNomeFat.Enabled = True
    TxtTipo.Enabled = True
    TxtCep.Enabled = True
    TxtEndereco.Enabled = True
    TxtNumero.Enabled = True
    TxtBairro.Enabled = True
    TxtCadastro.Enabled = True
    TxtFisJur.Enabled = True
    TxtEmpresa.Enabled = True
    TxtIerg.Enabled = True
    TxtCnpjCpf.Enabled = True
    TxtFone1.Enabled = True
    TxtFone2.Enabled = True
    TxtCelular.Enabled = True
    TxtFax.Enabled = True
    TxtEMail.Enabled = True
    TxtContaContabil.Enabled = True
    TxtCepCob.Enabled = True
    TxtEnderecoCob.Enabled = True
    TxtNumeroCob.Enabled = True
    TxtBairroCob.Enabled = True
    TxtCepEntr.Enabled = True
    CmdEndEntrega.Enabled = True
    TxtEnderecoEntr.Enabled = True
    TxtNumeroEntr.Enabled = True
    TxtBairroEntr.Enabled = True
    TxtVinculo.Enabled = True
    TxtReferencia.Enabled = True
    TxtObservacao.Enabled = True
    TxtAssociado.Enabled = True
    TxtCondicao1.Enabled = True
    TxtCondicao2.Enabled = True
    TxtLocal.Enabled = True
    TxtFormaPgto.Enabled = True
    TxtBoleto.Enabled = True
    TxtConceito.Enabled = True
    TxtRating.Enabled = True
    TxtAtivo.Enabled = True
    TxtRenovado.Enabled = True
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
        TxtCredito.Enabled = False
    End If
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    CmdEndEntrega.Enabled = False
    TxtNome.Enabled = False
    TxtNomeFat.Enabled = False
    TxtCredito.Enabled = False
    TxtConceitoAnterior.Enabled = False
    TxtTipo.Enabled = False
    TxtCep.Enabled = False
    TxtEndereco.Enabled = False
    TxtNumero.Enabled = False
    TxtBairro.Enabled = False
    TxtCadastro.Enabled = False
    TxtFisJur.Enabled = False
    TxtEmpresa.Enabled = False
    TxtIerg.Enabled = False
    TxtCnpjCpf.Enabled = False
    TxtFone1.Enabled = False
    TxtFone2.Enabled = False
    TxtCelular.Enabled = False
    TxtFax.Enabled = False
    TxtEMail.Enabled = False
    TxtContaContabil.Enabled = False
    TxtCepCob.Enabled = False
    TxtEnderecoCob.Enabled = False
    TxtNumeroCob.Enabled = False
    TxtBairroCob.Enabled = False
    TxtCepEntr.Enabled = False
    CmdEndEntrega.Enabled = False
    TxtEnderecoEntr.Enabled = False
    TxtNumeroEntr.Enabled = False
    TxtBairroEntr.Enabled = False
    TxtVinculo.Enabled = False
    TxtReferencia.Enabled = False
    TxtObservacao.Enabled = False
    TxtAssociado.Enabled = False
    TxtCondicao1.Enabled = False
    TxtCondicao2.Enabled = False
    TxtLocal.Enabled = False
    TxtFormaPgto.Enabled = False
    TxtBoleto.Enabled = False
    TxtConceito.Enabled = False
    TxtRating.Enabled = False
    TxtAtivo.Enabled = False
    TxtRenovado.Enabled = False
End Sub
Private Sub Desativa_CamposBlq()
    TxtNome.Enabled = False
    TxtNomeFat.Enabled = False
    TxtCep.Enabled = False
    TxtEndereco.Enabled = False
    TxtNumero.Enabled = False
    TxtBairro.Enabled = False
    TxtFisJur.Enabled = False
    TxtIerg.Enabled = False
    TxtCnpjCpf.Enabled = False
    TxtFone1.Enabled = False
    TxtFone2.Enabled = False
    TxtCelular.Enabled = False
    TxtFax.Enabled = False
    TxtEMail.Enabled = False
End Sub
Private Sub Ler_Tabela()
    Limpa_Campos
    On Error GoTo 1000
    SQL = " SELECT * FROM CadDestinatario  WHERE Codigo = " + MSqlStr(TblCadDestinatario("Codigo"))
    Set TblCadDestinatarioAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCadDestinatarioAux("Codigo"))) Then TxtCodigo = Trim(TblCadDestinatarioAux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblCadDestinatarioAux("Nome"))) Then TxtNome = Trim(TblCadDestinatarioAux("Nome")) Else TxtNome = ""
    If Not (IsNull(TblCadDestinatarioAux("Nomefat"))) Then TxtNomeFat = Trim(TblCadDestinatarioAux("Nomefat")) Else TxtNomeFat = ""
    If Not (IsNull(TblCadDestinatarioAux("Credito"))) Then TxtCredito = Trim(TblCadDestinatarioAux("Credito")) Else TxtCredito = ""
    If Not (IsNull(TblCadDestinatarioAux("ConceitoAnterior"))) Then TxtConceitoAnterior = Trim(TblCadDestinatarioAux("ConceitoAnterior")) Else TxtConceitoAnterior = ""
    If Not (IsNull(TblCadDestinatarioAux("Tipo"))) Then TxtTipo = Trim(TblCadDestinatarioAux("Tipo")) Else TxtTipo = ""
    If Not (IsNull(TblCadDestinatarioAux("Cep"))) Then TxtCep = Trim(TblCadDestinatarioAux("Cep")) Else TxtCep = ""
    If Not (IsNull(TblCadDestinatarioAux("Endereco"))) Then TxtEndereco = Trim(TblCadDestinatarioAux("Endereco")) Else TxtEndereco = ""
    If Not (IsNull(TblCadDestinatarioAux("Numero"))) Then TxtNumero = Trim(TblCadDestinatarioAux("Numero")) Else TxtNumero = ""
    If Not (IsNull(TblCadDestinatarioAux("Bairro"))) Then TxtBairro = Trim(TblCadDestinatarioAux("Bairro")) Else TxtBairro = ""
    If Not (IsNull(TblCadDestinatarioAux("Cadastro"))) Then TxtCadastro = Trim(TblCadDestinatarioAux("Cadastro")) Else TxtCadastro = ""
    If Not (IsNull(TblCadDestinatarioAux("Fisjur"))) Then TxtFisJur = Trim(TblCadDestinatarioAux("Fisjur")) Else TxtFisJur = ""
    If Not (IsNull(TblCadDestinatarioAux("Empresa"))) Then TxtEmpresa = Trim(TblCadDestinatarioAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblCadDestinatarioAux("Ierg"))) Then TxtIerg = Trim(TblCadDestinatarioAux("Ierg")) Else TxtIerg = ""
    If Not (IsNull(TblCadDestinatarioAux("Cnpjcpf"))) Then TxtCnpjCpf = Trim(TblCadDestinatarioAux("Cnpjcpf")) Else TxtCnpjCpf = ""
    If Not (IsNull(TblCadDestinatarioAux("Fone1"))) Then TxtFone1 = Trim(TblCadDestinatarioAux("Fone1")) Else TxtFone1 = ""
    If Not (IsNull(TblCadDestinatarioAux("Fone2"))) Then TxtFone2 = Trim(TblCadDestinatarioAux("Fone2")) Else TxtFone2 = ""
    If Not (IsNull(TblCadDestinatarioAux("Celular"))) Then TxtCelular = Trim(TblCadDestinatarioAux("Celular")) Else TxtCelular = ""
    If Not (IsNull(TblCadDestinatarioAux("Fax"))) Then TxtFax = Trim(TblCadDestinatarioAux("Fax")) Else TxtFax = ""
    If Not (IsNull(TblCadDestinatarioAux("Email"))) Then TxtEMail = Trim(TblCadDestinatarioAux("Email")) Else TxtEMail = ""
    If Not (IsNull(TblCadDestinatarioAux("Contacontabil"))) Then TxtContaContabil = Trim(TblCadDestinatarioAux("Contacontabil")) Else TxtContaContabil = ""
    If Not (IsNull(TblCadDestinatarioAux("Cepcob"))) Then TxtCepCob = Trim(TblCadDestinatarioAux("Cepcob")) Else TxtCepCob = ""
    If Not (IsNull(TblCadDestinatarioAux("Enderecocob"))) Then TxtEnderecoCob = Trim(TblCadDestinatarioAux("Enderecocob")) Else TxtEnderecoCob = ""
    If Not (IsNull(TblCadDestinatarioAux("Numerocob"))) Then TxtNumeroCob = Trim(TblCadDestinatarioAux("Numerocob")) Else TxtNumeroCob = ""
    If Not (IsNull(TblCadDestinatarioAux("Bairrocob"))) Then TxtBairroCob = Trim(TblCadDestinatarioAux("Bairrocob")) Else TxtBairroCob = ""
    If Not (IsNull(TblCadDestinatarioAux("Cepentr"))) Then TxtCepEntr = Trim(TblCadDestinatarioAux("Cepentr")) Else TxtCepEntr = ""
    If Not (IsNull(TblCadDestinatarioAux("Enderecoentr"))) Then TxtEnderecoEntr = Trim(TblCadDestinatarioAux("Enderecoentr")) Else TxtEnderecoEntr = ""
    If Not (IsNull(TblCadDestinatarioAux("Numeroentr"))) Then TxtNumeroEntr = Trim(TblCadDestinatarioAux("Numeroentr")) Else TxtNumeroEntr = ""
    If Not (IsNull(TblCadDestinatarioAux("Bairroentr"))) Then TxtBairroEntr = Trim(TblCadDestinatarioAux("Bairroentr")) Else TxtBairroEntr = ""
    If Not (IsNull(TblCadDestinatarioAux("Vinculo"))) Then TxtVinculo = Trim(TblCadDestinatarioAux("Vinculo")) Else TxtVinculo = ""
    If Not (IsNull(TblCadDestinatarioAux("Referencia"))) Then TxtReferencia = Trim(TblCadDestinatarioAux("Referencia")) Else TxtReferencia = ""
    If Not (IsNull(TblCadDestinatarioAux("Observacao"))) Then TxtObservacao = Trim(TblCadDestinatarioAux("Observacao")) Else TxtObservacao = ""
    If Not (IsNull(TblCadDestinatarioAux("Associado"))) Then TxtAssociado = Trim(TblCadDestinatarioAux("Associado")) Else TxtAssociado = ""
    If Not (IsNull(TblCadDestinatarioAux("Condicao1"))) Then TxtCondicao1 = Trim(TblCadDestinatarioAux("Condicao1")) Else TxtCondicao1 = ""
    If Not (IsNull(TblCadDestinatarioAux("Condicao2"))) Then TxtCondicao2 = Trim(TblCadDestinatarioAux("Condicao2")) Else TxtCondicao2 = ""
    If Not (IsNull(TblCadDestinatarioAux("Local"))) Then TxtLocal = Trim(TblCadDestinatarioAux("Local")) Else TxtLocal = ""
    If Not (IsNull(TblCadDestinatarioAux("FormaPgto"))) Then TxtFormaPgto = Trim(TblCadDestinatarioAux("FormaPgto")) Else TxtFormaPgto = ""
    If Not (IsNull(TblCadDestinatarioAux("Boleto"))) Then TxtBoleto = Trim(TblCadDestinatarioAux("Boleto")) Else TxtBoleto = ""
    If Not (IsNull(TblCadDestinatarioAux("Conceito"))) Then TxtConceito = Trim(TblCadDestinatarioAux("Conceito")) Else TxtConceito = ""
    If Not (IsNull(TblCadDestinatarioAux("Rating"))) Then TxtRating = Trim(TblCadDestinatarioAux("Rating")) Else TxtRating = ""
    If Not (IsNull(TblCadDestinatarioAux("Ativo"))) Then TxtAtivo = Trim(TblCadDestinatarioAux("Ativo")) Else TxtAtivo = ""
    If Not (IsNull(TblCadDestinatarioAux("Renovado"))) Then TxtRenovado = Trim(TblCadDestinatarioAux("Renovado")) Else TxtRenovado = ""
    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtCadastro: Mascara: TxtCadastro = MascRet
    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtRenovado: Mascara: TxtRenovado = MascRet
    MascTip = "99999999#,##": MascCpo = TxtCredito: Mascara: TxtCredito = MascRet
    DescricaoTipo
    DescricaoCep
    DescricaoCepCob
    DescricaoCepEntr
    DescricaoVinculo
    DescricaoAssociado
    DescricaoLocCobranca
    SQL = " SELECT SUM(Valor) AS Saldo FROM CartDocumento WHERE Devedor = " + MSqlStr(TxtCodigo)
    SQL = SQL + " AND Pagamento IS NULL"
    Set TblCartDocumento = AbreTabela.SqlSELECT(SQL)
    If Not (TblCartDocumento("Saldo")) Then
        MascTip = "99999999#,##": MascCpo = TblCartDocumento("Saldo"): Mascara: LblSaldo = MascRet
    Else
        LblSaldo = "0,00"
    End If
    Set TblCartDocumento = Nothing
    SQL = " SELECT SUM(Valor) AS Saldo FROM CartDocumento WHERE Devedor IN ("
    SQL = SQL + " SELECT Codigo FROM CadDestinatario  WHERE Vinculo IN ("
    SQL = SQL + " SELECT Vinculo FROM CadDestinatario  WHERE Codigo = " + MSqlStr(TxtCodigo) + ")"
    SQL = SQL + " ) AND Pagamento IS NULL"
    Set TblCartDocumento = AbreTabela.SqlSELECT(SQL)
    If Not (TblCartDocumento("Saldo")) Then
        MascTip = "99999999#,##": MascCpo = TblCartDocumento("Saldo"): Mascara: LblSaldoRede = MascRet
    Else
        LblSaldoRede = "0,00"
    End If
    Set TblCartDocumento = Nothing
    DescricaoCondicao2
    Screen.MousePointer = 0
    Codigo = TxtCodigo
1000
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DisplayEntrega
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtCodigo Then Exit Sub
    TabelaCriada = TxtCodigo
    '********************************************* ENTREGA **********************************************************************
    SQL = " DELETE CadDestinatarioEntregaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadDestinatarioEntregaTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadDestinatarioEntrega " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraEntregaDados.Enabled = True
    Else
        FraEntregaDados.Enabled = False
    End If
End Sub
Private Sub Gravar_Tabela()
    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Date): Mascara
    TxtRenovado = MascRet
    ListaAssociadoOk = False
    For A = 1 To 9999
        If Ass(A) = True Then
            ListaAssociadoOk = True
            Exit For
        End If
    Next A
    If InStr(Trim(LblAssociadoDescricao.Caption), "VENDEDORES DIVERSOS") <> 0 Then
        If Opcao = "I" Or Opcao = "A" Or Opcao = "R" Or Opcao = "C" Then
            SQL = " DELETE FROM " + TabelaDestinatarioAssociado + " WHERE Codigo = " + MSqlStr(TxtCodigo)
            AbreTabela.SqlSELECT (SQL)
            For A = 1 To 9999
                If Ass(A) = True Then
                    MascTip = "####": MascCpo = A: Mascara
                    SQL = " INSERT INTO " + TabelaDestinatarioAssociado + " (" + Chr(13)
                    SQL = SQL + " Codigo, " + Chr(13)
                    SQL = SQL + " Associado) " + Chr(13)
                    SQL = SQL + " VALUES( " + Chr(13)
                    SQL = SQL + MSqlStr(TxtCodigo) + " ," + Chr(13)
                    SQL = SQL + MSqlStr(MascRet) + " )"
                    AbreTabela.SqlSELECT (SQL)
                    Ass(A) = False
                End If
            Next A
        End If
        If Opcao = "E" Then
            SQL = " DELETE FROM " + TabelaDestinatarioAssociado + " WHERE Codigo = " + MSqlStr(TxtCodigo)
            AbreTabela.SqlSELECT (SQL)
        End If
    Else
        If ListaAssociadoOk = True Then
            SQL = " DELETE FROM " + TabelaDestinatarioAssociado + " WHERE Codigo = " + MSqlStr(TxtCodigo)
            AbreTabela.SqlSELECT (SQL)
        End If
    End If
    '****************************************************************************************************************************
    Dim Mult As Boolean
    Dim CpoTmp(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As TextBox
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Codigo": Set CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Nome": Set CpoTxt(NCpo) = TxtNome: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Nomefat": Set CpoTxt(NCpo) = TxtNomeFat: CpoMas(NCpo) = "A70"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Credito": Set CpoTxt(NCpo) = TxtCredito: CpoMas(NCpo) = "999999999#.##"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "ConceitoAnterior": Set CpoTxt(NCpo) = TxtConceitoAnterior: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Tipo": Set CpoTxt(NCpo) = TxtTipo: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Cep": Set CpoTxt(NCpo) = TxtCep: CpoMas(NCpo) = "########"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Endereco": Set CpoTxt(NCpo) = TxtEndereco: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Numero": Set CpoTxt(NCpo) = TxtNumero: CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Bairro": Set CpoTxt(NCpo) = TxtBairro: CpoMas(NCpo) = "A40"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Cadastro": Set CpoTxt(NCpo) = TxtCadastro: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Fisjur": Set CpoTxt(NCpo) = TxtFisJur: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Empresa": Set CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Ierg": Set CpoTxt(NCpo) = TxtIerg: CpoMas(NCpo) = "A18"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Cnpjcpf": Set CpoTxt(NCpo) = TxtCnpjCpf: CpoMas(NCpo) = "A18"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Fone1": Set CpoTxt(NCpo) = TxtFone1: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Fone2": Set CpoTxt(NCpo) = TxtFone2: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Celular": Set CpoTxt(NCpo) = TxtCelular: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Fax": Set CpoTxt(NCpo) = TxtFax: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Email": Set CpoTxt(NCpo) = TxtEMail: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Contacontabil": Set CpoTxt(NCpo) = TxtContaContabil: CpoMas(NCpo) = "A5"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Cepcob": Set CpoTxt(NCpo) = TxtCepCob: CpoMas(NCpo) = "########"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Enderecocob": Set CpoTxt(NCpo) = TxtEnderecoCob: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Numerocob": Set CpoTxt(NCpo) = TxtNumeroCob: CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Bairrocob": Set CpoTxt(NCpo) = TxtBairroCob: CpoMas(NCpo) = "A40"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Cepentr": Set CpoTxt(NCpo) = TxtCepEntr: CpoMas(NCpo) = "########"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Enderecoentr": Set CpoTxt(NCpo) = TxtEnderecoEntr: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Numeroentr": Set CpoTxt(NCpo) = TxtNumeroEntr: CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Bairroentr": Set CpoTxt(NCpo) = TxtBairroEntr: CpoMas(NCpo) = "A40"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Vinculo": Set CpoTxt(NCpo) = TxtVinculo: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Referencia": Set CpoTxt(NCpo) = TxtReferencia: CpoMas(NCpo) = "A255"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Observacao": Set CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A255"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Associado": Set CpoTxt(NCpo) = TxtAssociado: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Condicao1": Set CpoTxt(NCpo) = TxtCondicao1: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Condicao2": Set CpoTxt(NCpo) = TxtCondicao2: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Local": Set CpoTxt(NCpo) = TxtLocal: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "FormaPgto": Set CpoTxt(NCpo) = TxtFormaPgto: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Boleto": Set CpoTxt(NCpo) = TxtBoleto: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Conceito": Set CpoTxt(NCpo) = TxtConceito: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Rating": Set CpoTxt(NCpo) = TxtRating: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Ativo": Set CpoTxt(NCpo) = TxtAtivo: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Renovado": Set CpoTxt(NCpo) = TxtRenovado: CpoMas(NCpo) = "##/##/####"
    '********************************************* ENTREGA **********************************************************************
    SQL = " DELETE FROM CadDestinatarioEntrega WHERE Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = " DELETE FROM CadDestinatario  WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '***************************************** MULTIUSUARIO *****************************************************************
        Mult = False
10
        SQL = " SELECT * FROM CadDestinatario WHERE Codigo = " + MSqlStr(TxtCodigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            TxtCodigo = CStr(Val(Left(TxtCodigo, 5)) + 1)
            MascTip = "#####": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
            MCalcDac
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = " INSERT INTO CadDestinatario (" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + CpoTmp(A)
            End If
        Next A
        SQL = SQL + " , " + Chr(13)
        SQL = SQL + " UltimaAlteracao"
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + " VALUES( " + Chr(13)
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
                    CpoDad = MSqlStr(CpoTxt(A))
                    SQL = SQL + CpoDad
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                    SQL = SQL + CpoDad
                End If
            End If
        Next A
        SQL = SQL + " , " + Chr(13)
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Date): Mascara
        SQL = SQL + MascRetSql
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "UPDATE CadDestinatario SET "
        SQL = SQL + " Alterado = " + MSqlStr(CStr(Format(Date, "YYMMDD")) + CStr(Left(Time, 2) + Mid(Time, 4, 2)))
        SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        If Mult = True Then
            '************************************* ENTREGA **********************************************************************
            SQL = "UPDATE CadDestinatarioEntregaTmp SET Codigo = " + MSqlStr(TxtCodigo)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
        '***************************************** ENTREGA **********************************************************************
        SQL = " INSERT INTO CadDestinatarioEntrega "
        SQL = SQL + " SELECT * FROM CadDestinatarioEntregaTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CadDestinatario SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = MSqlStr(MascRet)
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = MSqlStr(Trim(CpoTxt(A)))
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                End If
                If A <> NCpo Then
                    SQL = SQL + CpoTmp(A) + " = " + CpoDad + " ," + Chr(13)
                Else
                    SQL = SQL + CpoTmp(A) + " = " + CpoDad
                End If
            Else
                If A <> NCpo Then
                    SQL = SQL + CpoTmp(A) + " = NULL , " + Chr(13)
                Else
                    SQL = SQL + CpoTmp(A) + " = NULL"
                End If
            End If
        Next A
        SQL = Replace(UCase(SQL), "NULL", "''")
        SQL = SQL + " , " + Chr(13)
        SQL = SQL + " UltimaAlteracao = "
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Date): Mascara
        SQL = SQL + MascRetSql
        SQL = SQL + Chr(13) + "WHERE Codigo = " + MSqlStr(Codigo)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "UPDATE CadDestinatario SET "
        SQL = SQL + " Alterado = " + MSqlStr(CStr(Format(Date, "YYMMDD")) + CStr(Left(Time, 2) + Mid(Time, 4, 2)))
        SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        '***************************************** ENTREGA **********************************************************************
        SQL = " INSERT INTO CadDestinatarioEntrega "
        SQL = SQL + " SELECT * FROM CadDestinatarioEntregaTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Screen.MousePointer = 0
    End If
    '****************************************************************************************************************************
    '    LIMITE DE CREDITO
    '****************************************************************************************************************************
    SQL = "UPDATE CadDestinatario SET " + Chr(13)
    MascTip = "9999999#.##": MascCpo = TxtCredito: Mascara
    SQL = SQL + " Credito = " + MSqlStr(MascRet) + "," + Chr(13)
    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Date): Mascara
    SQL = SQL + " UltimaAlteracao = " + MascRetSql
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Codigo IN(" + Chr(13)
    SQL = SQL + " SELECT Codigo FROM CadDestinatario  WHERE Vinculo IN ("
    SQL = SQL + " SELECT Vinculo FROM CadDestinatario  WHERE Codigo = " + MSqlStr(Codigo) + ")"
    SQL = SQL + " )"
    SQL = SQL + " AND " + Chr(13)
    MascTip = "9999999#.##": MascCpo = TxtCredito: Mascara
    SQL = SQL + " Credito <> " + MSqlStr(MascRet)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    GoTo ExitSub
    '****************************************************************************************************************************
ExitSub:
    If TxtTipo = "03" Or InStr(TxtObservacao, "SISTEMA COBRANÇA - CARTÃO NUM :") <> 0 Then
        CartaoCli = Left(MRight(TxtObservacao, "SISTEMA COBRANÇA - CARTÃO NUM :"), 7)
        SQL = "UPDATE CadCliente SET " + Chr(13)
        SQL = SQL + " Tipo = " + MSqlStr(TxtCondicao2) + Chr(13)
        SQL = SQL + " WHERE Cartao = " + MSqlStr(CartaoCli)
        AbreTabela.SqlSELECT (SQL)
        ExportarCobranca
    End If
End Sub
Private Sub Limpa_Campos()
    ListaAssociadoOk = False
    EndEntregaOk = False
    ListaAssociadoOk = False
    For A = 1 To 9999: Ass(A) = False: Next A
        LblCepDescricao = ""
        LblCepCobDescricao = ""
        LblCepEntrDescricao = ""
        LblTipoDescricao = ""
        LblVinculoDescricao = ""
        LblAssociadoDescricao = ""
        TxtCodigo = ""
        TxtNome = ""
        TxtNomeFat = ""
        TxtCredito = ""
        TxtConceitoAnterior = ""
        LblSaldo = ""
        LblSaldoRede = ""
        TxtTipo = ""
        TxtCep = ""
        TxtEndereco = ""
        TxtNumero = ""
        TxtBairro = ""
        TxtCadastro = ""
        TxtFisJur = ""
        TxtEmpresa = ""
        TxtIerg = ""
        TxtCnpjCpf = ""
        TxtFone1 = ""
        TxtFone2 = ""
        TxtCelular = ""
        TxtFax = ""
        TxtEMail = ""
        TxtContaContabil = ""
        TxtCepCob = ""
        TxtEnderecoCob = ""
        TxtNumeroCob = ""
        TxtBairroCob = ""
        TxtCepEntr = ""
        TxtEnderecoEntr = ""
        TxtNumeroEntr = ""
        TxtBairroEntr = ""
        TxtVinculo = ""
        TxtReferencia = ""
        TxtObservacao = ""
        TxtAssociado = ""
        TxtCondicao1 = ""
        TxtCondicao2 = ""
        TxtLocal = ""
        TxtFormaPgto = ""
        TxtBoleto = ""
        TxtConceito = ""
        TxtRating = ""
        TxtAtivo = ""
        TxtRenovado = ""
        FocoPoint = False
    TxtCodigo.BackColor = &H80000005
    '********************************************* ENTREGA **********************************************************************
    ScrollEntrega = 0
    For A = 0 To 5
        TxtGridEntrega(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = " DELETE CadDestinatarioEntregaTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadDestinatarioEntrega.Close
    On Error GoTo 0
    SQL = " SELECT 1 FROM DUAL"
    TblGridCadDestinatarioEntrega.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridEntrega.DataSource = TblGridCadDestinatarioEntrega
    '****************************************************************************************************************************
End Sub
Private Sub PosicionarGrid()
    '********************************************* ENTREGA **********************************************************************
    PosL = 400
    ScrollEntrega.Min = 0
    ScrollEntrega.Value = 0
    ScrollEntrega.Max = 0
    For A = 0 To 5
        TxtGridEntrega(A).Alignment = DBGridEntrega.Columns(A).Alignment
        TxtGridEntrega(A).Top = 0
        TxtGridEntrega(A).Left = PosL
        TxtGridEntrega(A).Width = DBGridEntrega.Columns(A).Width
        ScrollEntrega.Max = ScrollEntrega.Max + DBGridEntrega.Columns(A).Width
        PosL = PosL + DBGridEntrega.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraEntregaPrincipal.Caption = ""
    FraEntrega.Caption = ""
    FraEntregaBase.Caption = ""
    FraEntregaNavega.Caption = ""
    FraEntregaDados.Caption = ""
    FraEntregaBase.BorderStyle = 0
    FraEntregaNavega.BorderStyle = 0
    FraEntregaDados.BorderStyle = 0
    FraEntregaBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridEntrega.Left = 100
    DBGridEntrega.Top = 50
    DBGridEntrega.Height = 1500
    DBGridEntrega.Width = PosL
    '****************************************************************************************************************************
    FraEntrega.Left = 100
    FraEntrega.Top = 150
    FraEntrega.Height = 2800
    FraEntrega.Width = 10300
    '****************************************************************************************************************************
    FraEntregaBase.Left = 700
    FraEntregaBase.Top = 120
    FraEntregaBase.Height = 2100
    FraEntregaBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraEntregaNavega.Left = 0
    FraEntregaNavega.Top = 0
    FraEntregaNavega.Height = 1550
    FraEntregaNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraEntregaDados.Left = 0
    FraEntregaDados.Top = 1600
    FraEntregaDados.Height = 500
    FraEntregaDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraEntregaBotao.Left = 1000
    FraEntregaBotao.Top = 2300
    FraEntregaBotao.Height = 400
    FraEntregaBotao.Width = 1300
    '****************************************************************************************************************************
    CmdEntregaFirst.Left = 100
    CmdEntregaFirst.Top = 500
    CmdEntregaFirst.Height = 300
    CmdEntregaFirst.Width = 300
    '****************************************************************************************************************************
    CmdEntregaPrevious.Left = 100
    CmdEntregaPrevious.Top = 800
    CmdEntregaPrevious.Height = 300
    CmdEntregaPrevious.Width = 300
    '****************************************************************************************************************************
    CmdEntregaNext.Left = 100
    CmdEntregaNext.Top = 1100
    CmdEntregaNext.Height = 300
    CmdEntregaNext.Width = 300
    '****************************************************************************************************************************
    CmdEntregaLast.Left = 100
    CmdEntregaLast.Top = 1400
    CmdEntregaLast.Height = 300
    CmdEntregaLast.Width = 300
    '****************************************************************************************************************************
    CmdEntregaScroll.Left = 500
    '****************************************************************************************************************************
End Sub
Private Sub ScrollEntrega_Change()
    '********************************************* ENTREGA **********************************************************************
    FraEntregaNavega.Left = -ScrollEntrega.Value
    FraEntregaDados.Left = -ScrollEntrega.Value
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraEntregaDados.Enabled = True
    Else
        FraEntregaDados.Enabled = False
    End If
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 1 Then
        If Opcao = "I" Or Opcao = "A" Then
            CmdEntrega_Click (0)
        Else
            CmdEntrega(0).SetFocus
        End If
    End If
End Sub
Private Sub Botao_Gravar()
    Dim Controle As Control
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " COLUMN_NAME  AS Coluna ,NULLABLE  AS Nulo " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ALL_TAB_COLUMNS " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + "  TABLE_NAME = " + MSqlStr(UCase("CadDestinario")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " OWNER =" + MSqlStr(UCase(CaminhoOracle))
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " NULLABLE = " + MSqlStr("N") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            For Each Controle In Me
                If TypeOf Controle Is TextBox Then
                    If UCase(Controle.Name) = UCase("Txt" + TblCons("Coluna")) Then
                        If Controle = "" Then Controle.SetFocus: Set TblCons = Nothing: Exit Sub
                    End If
                End If
            Next
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
    If TxtNome = "" Then TxtNome.SetFocus: Exit Sub
    If TxtNomeFat = "" Then TxtNomeFat.SetFocus: Exit Sub
    If TxtCredito = "" Then TxtCredito.SetFocus: Exit Sub
    'If TxtConceitoAnterior = "" Then TxtConceitoAnterior.SetFocus: Exit Sub
    If TxtTipo = "" Then TxtTipo.SetFocus: Exit Sub
    If TxtCep = "" Then TxtCep.SetFocus: Exit Sub
    If TxtEndereco = "" Then TxtEndereco.SetFocus: Exit Sub
    'If TxtNumero = "" Then TxtNumero.SetFocus: Exit Sub
    'If TxtBairro = "" Then TxtBairro.SetFocus: Exit Sub
    If TxtCadastro = "" Then TxtCadastro.SetFocus: Exit Sub
    If TxtFisJur = "" Then TxtFisJur.SetFocus: Exit Sub
    If TxtEmpresa = "" Then TxtEmpresa.SetFocus: Exit Sub
    If TxtIerg = "" Then TxtIerg.SetFocus: Exit Sub
    If TxtCnpjCpf = "" Then TxtCnpjCpf.SetFocus: Exit Sub
    'If TxtFone1 = "" Then TxtFone1.SetFocus: Exit Sub
    'If TxtFone2 = "" Then TxtFone2.SetFocus: Exit Sub
    'If TxtCelular = "" Then TxtCelular.SetFocus: Exit Sub
    'If TxtFax = "" Then TxtFax.SetFocus: Exit Sub
    'If TxtEMail = "" Then TxtEMail.SetFocus: Exit Sub
    'If TxtContaContabil = "" Then TxtContaContabil.SetFocus: Exit Sub
    'If TxtCepCob = "" Then TxtCepCob.SetFocus: Exit Sub
    'If TxtEnderecoCob = "" Then TxtEnderecoCob.SetFocus: Exit Sub
    'If TxtNumeroCob = "" Then TxtNumeroCob.SetFocus: Exit Sub
    'If TxtBairroCob = "" Then TxtBairroCob.SetFocus: Exit Sub
    'If TxtCepEntr = "" Then TxtCepEntr.SetFocus: Exit Sub
    'If TxtEnderecoEntr = "" Then TxtEnderecoEntr.SetFocus: Exit Sub
    'If TxtNumeroEntr = "" Then TxtNumeroEntr.SetFocus: Exit Sub
    'If TxtBairroEntr = "" Then TxtBairroEntr.SetFocus: Exit Sub
    If TxtVinculo = "" Then TxtVinculo.SetFocus: Exit Sub
    'If TxtReferencia = "" Then TxtReferencia.SetFocus: Exit Sub
    'If TxtObservacao = "" Then TxtObservacao.SetFocus: Exit Sub
    If TxtAssociado = "" Then TxtAssociado.SetFocus: Exit Sub
    If TxtCondicao1 = "" Then TxtCondicao1.SetFocus: Exit Sub
    'If TxtCondicao2 = "" Then TxtCondicao2.SetFocus: Exit Sub
    If TxtLocal = "" Then TxtLocal.SetFocus: Exit Sub
    If TxtFormaPgto = "" Then TxtFormaPgto.SetFocus: Exit Sub
    If Not (TxtBoleto = "" Or TxtBoleto = "X") Then TxtBoleto.SetFocus: Exit Sub
    If TxtConceito = "" Then TxtConceito.SetFocus: Exit Sub
    If TxtRating = "" Then TxtRating.SetFocus: Exit Sub
    If Not (TxtAtivo = "" Or TxtAtivo = "X") Then TxtAtivo.SetFocus: Exit Sub
    If TxtRenovado = "" Then TxtRenovado.SetFocus: Exit Sub
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    If Button.Key = "CmdIncluir" Then
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCodigo.SetFocus
    End If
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
        On Error Resume Next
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
        OptCodigo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        FrmRelCadDestinatario.Show
        Unload Me
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadDestinatario.Show
    End If
    If Button.Key = "CmdTipo" Then
        FrmCadDestinatarioTipo.Show
    End If
    If Button.Key = "CmdRating" Then
        Rating
    End If
    If Button.Key = "CmdFornecedor" Then
        Desativa_Botao
        FraPrincipal.Visible = False
        Me.Hide
        Msg = MsgBox("Deseja Importar Fornecedores como Destinatario ???", vbQuestion + vbYesNo, "Atenção !!!")
        If Msg = vbYes Then ImportarFornecedor
        Me.Hide
        Msg = MsgBox("Deseja Importar Funcionários como Destinatario ???", vbQuestion + vbYesNo, "Atenção !!!")
        If Msg = vbYes Then ImportarFuncionario
        Me.Show: DoEvents
        FraPrincipal.Visible = True
        Ativa_Botao
        Exit Sub
    End If
    If Button.Key = "CmdCredito" Then
        Opcao = "R"
        Desativa_Botao
        Gravar.Caption = "&Alterar Crédito"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        Msg = MsgBox("Deseja ajustar agora o conceito de Destinatarios Baseado no saldo Destinatario ???", vbQuestion + vbYesNo, "Atenção !!!")
        If Msg = vbYes Then
            Titulo = Me.Caption
            Screen.MousePointer = vbHourglass
            SQL = " SELECT * FROM CadDestinatario  "
            SQL = SQL + " WHERE Ativo = " + MSqlStr("X") + " ORDER BY Codigo"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Me.Caption = "Verificando Saldo e Ajustando Conceito do Destinatario : " + TblCons("Codigo") + "-" + TblCons("Nome")
                SQL = " SELECT SUM(Valor) AS Saldo FROM CartDocumento WHERE Devedor IN ("
                SQL = SQL + " SELECT Codigo FROM CadDestinatario  WHERE Vinculo IN ("
                SQL = SQL + " SELECT Vinculo FROM CadDestinatario  WHERE Codigo = " + MSqlStr(TblCons("Codigo")) + ")"
                SQL = SQL + " ) AND Pagamento IS NULL"
                Set TblCartDocumento = AbreTabela.SqlSELECT(SQL)
                If Not (TblCartDocumento("Saldo")) Then
                    Saldo = TblCartDocumento("Saldo")
                Else
                    Saldo = 0
                End If
                Set TblCartDocumento = Nothing
                If Saldo >= TblCons("Credito") Then
                    SQL = "UPDATE CadDestinatario SET " + Chr(13)
                    SQL = SQL + " ConceitoAnterior = Conceito" + "," + Chr(13)
                    SQL = SQL + " Conceito = " + MSqlStr("X") + "," + Chr(13)
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Date): Mascara
                    SQL = SQL + " UltimaAlteracao = " + MascRetSql
                    SQL = SQL + " WHERE" + Chr(13)
                    SQL = SQL + " Codigo=" + MSqlStr(TblCons("Codigo"))
                    AbreTabela.SqlSELECT (SQL)
                Else
                    If TblCons("Conceito") <> TblCons("ConceitoAnterior") Then
                        SQL = "UPDATE CadDestinatario SET " + Chr(13)
                        SQL = SQL + " Conceito = ConceitoAnterior " + "," + Chr(13)
                        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Date): Mascara
                        SQL = SQL + " UltimaAlteracao = " + MascRetSql
                        SQL = SQL + " WHERE" + Chr(13)
                        SQL = SQL + " Codigo=" + MSqlStr(TblCons("Codigo"))
                        AbreTabela.SqlSELECT (SQL)
                    End If
                End If
                TblCons.MoveNext
            Wend
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Screen.MousePointer = 0
            Me.Caption = Titulo
        End If
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdReserva" Then
        Msg = MsgBox("Deseja Sincronizar Destinatários para a Loja " + TblWorkEmp("Empresa") + " ???", vbQuestion + vbYesNo, "Atenção !!!")
        Desativa_Botao
        Gravar.Caption = ""
        Gravar.Enabled = False
        Limpa_Campos
        If Msg = vbYes Then
            SQL = " SELECT COUNT(*) FROM CadDestinatario@" + ServicoLoja + TblWorkEmp("Empresa") + " WHERE LPAD(NOME,3) = " + MSqlStr("#" + TblWorkEmp("Empresa"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            QtdInc = 100 - TblCons(0)
            If QtdInc < 0 Then QtdInc = 0
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = " SELECT Max(Codigo) FROM CadDestinatario WHERE Codigo > " + MSqlStr("10000-0") + " ORDER BY Codigo"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            TxtCodigo = MNull(TblCons(0))
            Opcao = "I"
            TxtEmpresa = TblWorkEmp("Empresa")
            TxtNome = "#" + TblWorkEmp("Empresa") + " <<<-RESERVADO PARA LOJA:" + TblWorkEmp("Empresa")
            TxtNomeFat = "#" + TblWorkEmp("Empresa") + " <<<-RESERVADO PARA LOJA:" + TblWorkEmp("Empresa")
            TxtLocal = "01"
            TxtLocal = "00"
            TxtAssociado = "0000"
            Titulo = Me.Caption
            For A = 1 To QtdInc
                '********************************* INCLUINDO NA MATRIZ **********************************************************
                TxtCodigo = Left(TxtCodigo, 5) + 1
                MascTip = "#####": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
                MCalcDac
                TxtVinculo = TxtCodigo
                Me.Caption = "Gerando :" + TxtCodigo + "   Registro : " + CStr(A) + " ..."
                Gravar_Tabela
                '********************************* INCLUINDO NA LOJA ************************************************************
                TabelaDestinatario = TabelaDestinatario + "@" + ServicoLoja + TblWorkEmp("Empresa")
                Gravar_Tabela
                TabelaDestinatario = Replace(TabelaDestinatario, "@" + ServicoLoja + TblWorkEmp("Empresa"), "")
                DoEvents
            Next A
            '********************************************************************************************************************
            SQL = " SELECT Codigo FROM CadDestinatario WHERE LPAD(NOME,3) = " + MSqlStr("#" + TblWorkEmp("Empresa"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                SQL = " SELECT * FROM CadDestinatario@" + ServicoLoja + TblWorkEmp("Empresa") + " WHERE Codigo = " + MSqlStr(TblCons("Codigo"))
                Set TblCadDestinatarioAux = AbreTabela.SqlSELECT(SQL)
                If Not (IsNull(TblCadDestinatarioAux("Codigo"))) Then TxtCodigo = Trim(TblCadDestinatarioAux("Codigo")) Else TxtCodigo = ""
                Codigo = TxtCodigo
                Me.Caption = "Ajustando :" + TxtCodigo
                If Not (IsNull(TblCadDestinatarioAux("Nome"))) Then TxtNome = Trim(TblCadDestinatarioAux("Nome")) Else TxtNome = ""
                If Not (IsNull(TblCadDestinatarioAux("Nomefat"))) Then TxtNomeFat = Trim(TblCadDestinatarioAux("Nomefat")) Else TxtNomeFat = ""
                If Not (IsNull(TblCadDestinatarioAux("Credito"))) Then TxtCredito = Trim(TblCadDestinatarioAux("Credito")) Else TxtCredito = ""
                If Not (IsNull(TblCadDestinatarioAux("ConceitoAnterior"))) Then TxtConceitoAnterior = Trim(TblCadDestinatarioAux("ConceitoAnterior")) Else TxtConceitoAnterior = ""
                If Not (IsNull(TblCadDestinatarioAux("Tipo"))) Then TxtTipo = Trim(TblCadDestinatarioAux("Tipo")) Else TxtTipo = ""
                If Not (IsNull(TblCadDestinatarioAux("Cep"))) Then TxtCep = Trim(TblCadDestinatarioAux("Cep")) Else TxtCep = ""
                If Not (IsNull(TblCadDestinatarioAux("Endereco"))) Then TxtEndereco = Trim(TblCadDestinatarioAux("Endereco")) Else TxtEndereco = ""
                If Not (IsNull(TblCadDestinatarioAux("Numero"))) Then TxtNumero = Trim(TblCadDestinatarioAux("Numero")) Else TxtNumero = ""
                If Not (IsNull(TblCadDestinatarioAux("Bairro"))) Then TxtBairro = Trim(TblCadDestinatarioAux("Bairro")) Else TxtBairro = ""
                If Not (IsNull(TblCadDestinatarioAux("Cadastro"))) Then TxtCadastro = Trim(TblCadDestinatarioAux("Cadastro")) Else TxtCadastro = ""
                If Not (IsNull(TblCadDestinatarioAux("Fisjur"))) Then TxtFisJur = Trim(TblCadDestinatarioAux("Fisjur")) Else TxtFisJur = ""
                If Not (IsNull(TblCadDestinatarioAux("Empresa"))) Then TxtEmpresa = Trim(TblCadDestinatarioAux("Empresa")) Else TxtEmpresa = ""
                If Not (IsNull(TblCadDestinatarioAux("Ierg"))) Then TxtIerg = Trim(TblCadDestinatarioAux("Ierg")) Else TxtIerg = ""
                If Not (IsNull(TblCadDestinatarioAux("Cnpjcpf"))) Then TxtCnpjCpf = Trim(TblCadDestinatarioAux("Cnpjcpf")) Else TxtCnpjCpf = ""
                If Not (IsNull(TblCadDestinatarioAux("Fone1"))) Then TxtFone1 = Trim(TblCadDestinatarioAux("Fone1")) Else TxtFone1 = ""
                If Not (IsNull(TblCadDestinatarioAux("Fone2"))) Then TxtFone2 = Trim(TblCadDestinatarioAux("Fone2")) Else TxtFone2 = ""
                If Not (IsNull(TblCadDestinatarioAux("Celular"))) Then TxtCelular = Trim(TblCadDestinatarioAux("Celular")) Else TxtCelular = ""
                If Not (IsNull(TblCadDestinatarioAux("Fax"))) Then TxtFax = Trim(TblCadDestinatarioAux("Fax")) Else TxtFax = ""
                If Not (IsNull(TblCadDestinatarioAux("Email"))) Then TxtEMail = Trim(TblCadDestinatarioAux("Email")) Else TxtEMail = ""
                If Not (IsNull(TblCadDestinatarioAux("Contacontabil"))) Then TxtContaContabil = Trim(TblCadDestinatarioAux("Contacontabil")) Else TxtContaContabil = ""
                If Not (IsNull(TblCadDestinatarioAux("Cepcob"))) Then TxtCepCob = Trim(TblCadDestinatarioAux("Cepcob")) Else TxtCepCob = ""
                If Not (IsNull(TblCadDestinatarioAux("Enderecocob"))) Then TxtEnderecoCob = Trim(TblCadDestinatarioAux("Enderecocob")) Else TxtEnderecoCob = ""
                If Not (IsNull(TblCadDestinatarioAux("Numerocob"))) Then TxtNumeroCob = Trim(TblCadDestinatarioAux("Numerocob")) Else TxtNumeroCob = ""
                If Not (IsNull(TblCadDestinatarioAux("Bairrocob"))) Then TxtBairroCob = Trim(TblCadDestinatarioAux("Bairrocob")) Else TxtBairroCob = ""
                If Not (IsNull(TblCadDestinatarioAux("Cepentr"))) Then TxtCepEntr = Trim(TblCadDestinatarioAux("Cepentr")) Else TxtCepEntr = ""
                If Not (IsNull(TblCadDestinatarioAux("Enderecoentr"))) Then TxtEnderecoEntr = Trim(TblCadDestinatarioAux("Enderecoentr")) Else TxtEnderecoEntr = ""
                If Not (IsNull(TblCadDestinatarioAux("Numeroentr"))) Then TxtNumeroEntr = Trim(TblCadDestinatarioAux("Numeroentr")) Else TxtNumeroEntr = ""
                If Not (IsNull(TblCadDestinatarioAux("Bairroentr"))) Then TxtBairroEntr = Trim(TblCadDestinatarioAux("Bairroentr")) Else TxtBairroEntr = ""
                If Not (IsNull(TblCadDestinatarioAux("Vinculo"))) Then TxtVinculo = Trim(TblCadDestinatarioAux("Vinculo")) Else TxtVinculo = ""
                If Not (IsNull(TblCadDestinatarioAux("Referencia"))) Then TxtReferencia = Trim(TblCadDestinatarioAux("Referencia")) Else TxtReferencia = ""
                If Not (IsNull(TblCadDestinatarioAux("Observacao"))) Then TxtObservacao = Trim(TblCadDestinatarioAux("Observacao")) Else TxtObservacao = ""
                If Not (IsNull(TblCadDestinatarioAux("Associado"))) Then TxtAssociado = Trim(TblCadDestinatarioAux("Associado")) Else TxtAssociado = ""
                If Not (IsNull(TblCadDestinatarioAux("Condicao1"))) Then TxtCondicao1 = Trim(TblCadDestinatarioAux("Condicao1")) Else TxtCondicao1 = ""
                If Not (IsNull(TblCadDestinatarioAux("Condicao2"))) Then TxtCondicao2 = Trim(TblCadDestinatarioAux("Condicao2")) Else TxtCondicao2 = ""
                If Not (IsNull(TblCadDestinatarioAux("Local"))) Then TxtLocal = Trim(TblCadDestinatarioAux("Local")) Else TxtLocal = ""
                If Not (IsNull(TblCadDestinatarioAux("FormaPgto"))) Then TxtFormaPgto = Trim(TblCadDestinatarioAux("FormaPgto")) Else TxtFormaPgto = ""
                If Not (IsNull(TblCadDestinatarioAux("Boleto"))) Then TxtBoleto = Trim(TblCadDestinatarioAux("Boleto")) Else TxtBoleto = ""
                If Not (IsNull(TblCadDestinatarioAux("Conceito"))) Then TxtConceito = Trim(TblCadDestinatarioAux("Conceito")) Else TxtConceito = ""
                If Not (IsNull(TblCadDestinatarioAux("Rating"))) Then TxtRating = Trim(TblCadDestinatarioAux("Rating")) Else TxtRating = ""
                If Not (IsNull(TblCadDestinatarioAux("Ativo"))) Then TxtAtivo = Trim(TblCadDestinatarioAux("Ativo")) Else TxtAtivo = ""
                If Not (IsNull(TblCadDestinatarioAux("Renovado"))) Then TxtRenovado = Trim(TblCadDestinatarioAux("Renovado")) Else TxtRenovado = ""
                MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtCadastro: Mascara: TxtCadastro = MascRet
                MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtRenovado: Mascara: TxtRenovado = MascRet
                MascTip = "99999999#,##": MascCpo = TxtCredito: Mascara: TxtCredito = MascRet
                Opcao = "A"
                Gravar_Tabela
                DoEvents
                TblCons.MoveNext
            Wend
            Set TblCons = Nothing
        End If
        Me.Caption = Titulo
        Ativa_Botao
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
    If Button.Key = "CmdSobre" Then
        HelpHtm = "F:\Integrado\Help\" + Mid(Me.Name, 4) + ".Htm"
        FrmHelpHtm.Show
        Exit Sub
    End If
    If Button.Key = "CmdReSize" Then
        Me.Width = Me.Width * 1.1
        Me.Height = Me.Height * 1.1
        Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        If Codigo <> TxtCodigo Then
            SQL = " SELECT Codigo FROM CadDestinatario  WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblCadDestinatario = AbreTabela.SqlSELECT(SQL)
            If Not (TblCadDestinatario.EOF) Then
                MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
                TxtCodigo.SetFocus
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
    OptCodigo_Click
    Proximo.SetFocus
    Exit Sub
End Sub

Private Sub CmdOkEfetivar_Click()
    If TxtCodigo = "" Then Exit Sub
    For A = 0 To 5
        TxtGridEntrega(A) = ""
    Next A
    Botao_Gravar
End Sub
Private Sub CmdEndEntrega_Click()
    EndEntregaOk = True
    FraEndEntrega.Visible = True
    SQL = " SELECT Sequencia FROM CadDestinatarioEntregaTmp WHERE Codigo = " + MSqlStr(TxtCodigo) + " AND Sequencia = '001'"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        SQL = " INSERT INTO CadDestinatarioEntregaTmp" + Chr(13)
        SQL = SQL + "  SELECT Codigo,'001',CepEntr,EnderecoEntr,NumeroEntr,BairroEntr FROM CadDestinatario WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    LblEndEntrega = "ULT.END.ENTREGA:" + TxtEnderecoEntr + " " + MNull(TxtNumeroEntr) + " " + TxtBairroEntr + TxtCepEntr + "-" + LblCepEntrDescricao
    '****************************************************************************************************************************
    DisplayEntrega
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    For A = 0 To 5
        TxtGridEntrega(A) = ""
        If Opcao = "I" Or Opcao = "A" Then
           TxtGridEntrega(A).Visible = True
        Else
           TxtGridEntrega(A).Visible = False
        End If
    Next A
    '****************************************************************************************************************************
    For A = 1 To 3
        If Opcao = "I" Or Opcao = "A" Then
           CmdEntrega(A).Visible = True
        Else
           CmdEntrega(A).Visible = False
        End If
    Next A
    '****************************************************************************************************************************
    TxtGridEntrega(0).SetFocus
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
    TxtCodigo.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    On Error Resume Next
    TblCadDestinatario.MoveFirst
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
    On Error Resume Next
    If TblCadDestinatario.BOF Then Exit Sub
    TblCadDestinatario.MovePrevious
    If TblCadDestinatario.BOF Then Exit Sub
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
    On Error Resume Next
    If TblCadDestinatario.EOF Then Exit Sub
    TblCadDestinatario.MoveNext
    If TblCadDestinatario.EOF Then Exit Sub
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
    TblCadDestinatario.MoveLast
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
    If Navega.Value + Valor >= 0 Or Navega.Value + Valor <= Navega.Max Then
        Navega.SelStart = Navega.Value + Valor
    End If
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
    TblCadDestinatario.MoveFirst
    TblCadDestinatario.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    SQL = " SELECT Count(*) AS Registro FROM CadDestinatario "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Navega.SelStart = 1
    Navega.Max = TblCons("Registro")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Codigo FROM CadDestinatario  ORDER BY Codigo"
    Set TblCadDestinatario = AbreTabela.SqlSELECT(SQL)
    TblCadDestinatario.MoveFirst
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
    SQL = " SELECT Count(*) AS Registro FROM CadDestinatario "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Navega.SelStart = 1
    Navega.Max = TblCons("Registro")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Codigo FROM CadDestinatario  ORDER BY Nome"
    Set TblCadDestinatario = AbreTabela.SqlSELECT(SQL)
    TblCadDestinatario.MoveFirst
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
    On Error GoTo 999
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        TxtCodigo = PSqlCodDisp("CadDestinatario", , "50000-0")
        Screen.MousePointer = 0
    End If
    Set TblCadDestinatario = Nothing
    MensStatusBar "[F1]-Grid"
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
    TxtCodigo.BackColor = &H80000016
    Exit Sub
999
    MsgBox "Erro: " + CStr(Err.Number) + Chr(13) + "Descrição: " + Err.Description, vbExclamation, "Atenção !!!"
    Ativa_Botao
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodigo = ""
        FocoPoint = True
        Set Foco = FrmCadDestinatario.TxtCodigo
        FrmGridCadDestinatario.Show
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
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCodigo_LostFocus()
    MensStatusBar ""
    '****************************************************************************************************************************
    If EndEntregaOk = True Then
       Exit Sub
    End If
    If TxtCodigo = "" Then Exit Sub
    MascTip = "#####": MascCpo = Left(TxtCodigo, 5): Mascara: TxtCodigo = MascRet
    MCalcDac
    If Val(Left(TxtCodigo, 5)) < 10000 And (Opcao = "I" Or Opcao = "E" Or Opcao = "A") Then
        Me.Hide
        MsgBox "Dados principais somente pelo cadastro de FONECEDORES", vbExclamation, "Atenção !!!"
        Me.Show: DoEvents
        Desativa_CamposBlq
    End If
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If Val(TxtCodigo) = 0 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If Opcao = "I" Or Opcao = "A" Then
       If TxtCodigo = "00001-9" Or TxtCodigo = "00002-7" Or TxtCodigo = "00003-5" Then
          Ms = "CODIGO 00001-9 EMPRESA MATRIZ" + vbCrLf
          Ms = Ms + "CODIGO 00002-7 ESCRITÓRIO" + vbCrLf
          Ms = Ms + "CODIGO 00003-5 TROCAS CNPJ 50-70"
          MsgBox Ms, vbExclamation, "Atenção !!!"
       End If
    End If
    
    SQL = " SELECT Codigo FROM CadDestinatario  WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadDestinatario = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadDestinatario.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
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
        If Opcao = "A" Or Opcao = "R" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "R" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
1000
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub TxtNome_GotFocus()
    TxtNome.SelStart = 0
    TxtNome.SelLength = Len(TxtNome)
    TxtNome.BackColor = &H80000016
End Sub
Private Sub TxtNome_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
    TxtNome = Trim(TxtNome)
End Sub
Private Sub TxtNomefat_GotFocus()
    If TxtNomeFat = "" Then
        TxtNomeFat = TxtNome
    End If
    TxtNomeFat.SelStart = 0
    TxtNomeFat.SelLength = Len(TxtNomeFat)
    TxtNomeFat.BackColor = &H80000016
End Sub
Private Sub TxtNomefat_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNomefat_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtNomefat_LostFocus()
    TxtNomeFat.BackColor = &H80000005
    TxtNomeFat = Trim(TxtNomeFat)
End Sub
Private Sub TxtCredito_GotFocus()
    If TxtCodigo <> "" And TxtCredito = "" Then TxtCredito = "0"
    If TxtCredito = "" Then
        TxtCredito = TxtCredito
    End If
    TxtCredito.SelStart = 0
    TxtCredito.SelLength = Len(TxtCredito)
    TxtCredito.BackColor = &H80000016
End Sub
Private Sub TxtCredito_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCredito_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Opcao = "R" Then
            Botao_Gravar
        Else
            SendKeys "{TAB}"
            Exit Sub
        End If
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCredito_LostFocus()
    TxtCredito.BackColor = &H80000005
    If Len(TxtCredito) <> 0 Then
        MascTip = "99999999#,##": MascCpo = TxtCredito: Mascara: TxtCredito = MascRet
    End If
End Sub
Private Sub TxtConceitoAnterior_GotFocus()
    If TxtConceitoAnterior = "" Then
        TxtConceitoAnterior = TxtNome
    End If
    TxtConceitoAnterior.SelStart = 0
    TxtConceitoAnterior.SelLength = Len(TxtConceitoAnterior)
    TxtConceitoAnterior.BackColor = &H80000016
End Sub
Private Sub TxtConceitoAnterior_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtConceitoAnterior_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtConceitoAnterior_LostFocus()
    TxtConceitoAnterior.BackColor = &H80000005
    TxtConceitoAnterior = Trim(TxtConceitoAnterior)
End Sub
Private Sub TxtTipo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipo.SelStart = 0
    TxtTipo.SelLength = Len(TxtTipo)
    TxtTipo.BackColor = &H80000016
End Sub
Private Sub TxtTipo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipo = ""
        FocoPoint = True
        Set Foco = FrmCadDestinatario.TxtTipo
        FrmGridCadDestinatarioTipo.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtTipo_LostFocus()
    MensStatusBar ""
    If Len(TxtTipo) <> 0 Then
        MascTip = "##": MascCpo = TxtTipo: Mascara: TxtTipo = MascRet
    End If
    DescricaoTipo
    TxtTipo.BackColor = &H80000005
End Sub
Private Sub DescricaoTipo()
    SQL = " SELECT * FROM " + TabelaDestinatarioTipo + " WHERE Codigo = " + MSqlStr(TxtTipo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoDescricao.Caption = TblCons("Nome")
    Else
        If Opcao <> "C" Then
            LblTipoDescricao.Caption = ""
            If TxtTipo <> "" Then
                MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
                TxtTipo.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCep_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCep.SelStart = 0
    TxtCep.SelLength = Len(TxtCep)
    TxtCep.BackColor = &H80000016
End Sub
Private Sub TxtCep_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCep = ""
        FocoPoint = True
        Set Foco = Me.TxtCep
        FrmGridCepPadrao.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCep_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCep_LostFocus()
    MensStatusBar ""
    If Len(TxtCep) <> 0 Then
        MascTip = "########": MascCpo = TxtCep: Mascara: TxtCep = MascRet
    End If
    DescricaoCep
    TxtCep.BackColor = &H80000005
End Sub
Private Sub DescricaoCep()
    If EndEntregaOk = True Then
       Exit Sub
    End If
    CepPadrao = TxtCep: VerCepPadrao
    SQL = " SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCepDescricao.Caption = Trim(TblCons("Nome")) + "/" + TblCons("Uf")
        If Not IsNull(TblCons("Endereco")) And TxtEndereco = "" Then TxtEndereco = TblCons("Endereco")
        If Not IsNull(TblCons("Bairro")) And TxtBairro = "" Then TxtBairro = TblCons("Bairro")
        IeUf = TblCons("Uf")
        IeIns = TxtIerg
        ValidarIE
        If IeInvalido = False Then TxtIerg.SetFocus
    Else
        LblCepDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtCep <> "" Then
                MsgBox "CEP Não Cadastrado", vbExclamation, "Atenção !!!"
                If Opcao = "A" Or Opcao = "R" Then TxtCep = ""
                TxtCep.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEndereco_GotFocus()
    TxtEndereco.SelStart = 0
    TxtEndereco.SelLength = Len(TxtEndereco)
    TxtEndereco.BackColor = &H80000016
End Sub
Private Sub TxtEndereco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEndereco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEndereco_LostFocus()
    TxtEndereco.BackColor = &H80000005
End Sub
Private Sub TxtNumero_GotFocus()
    TxtNumero.SelStart = 0
    TxtNumero.SelLength = Len(TxtNumero)
    TxtNumero.BackColor = &H80000016
End Sub
Private Sub TxtNumero_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNumero_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNumero_LostFocus()
    TxtNumero.BackColor = &H80000005
End Sub
Private Sub TxtBairro_GotFocus()
    TxtBairro.SelStart = 0
    TxtBairro.SelLength = Len(TxtBairro)
    TxtBairro.BackColor = &H80000016
End Sub
Private Sub TxtBairro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBairro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBairro_LostFocus()
    TxtBairro.BackColor = &H80000005
End Sub
Private Sub TxtCadastro_GotFocus()
    If Opcao = "I" And (TxtCadastro = "" Or Val(TxtCadastro) = 0) Then
        TxtCadastro = CStr(TblWorkEmp("Data"))
    End If
    TxtCadastro.SelStart = 0
    TxtCadastro.SelLength = Len(TxtCadastro)
    TxtCadastro.BackColor = &H80000016
End Sub
Private Sub TxtCadastro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCadastro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCadastro_LostFocus()
    TxtCadastro.BackColor = &H80000005
    If Len(TxtCadastro) <> 0 Then
        Set Foco = Me.TxtCadastro
        MascTip = "##/##/####": MascCpo = TxtCadastro: Mascara: TxtCadastro = MascRet
    End If
End Sub
Private Sub TxtFisjur_GotFocus()
    TxtFisJur.SelStart = 0
    TxtFisJur.SelLength = Len(TxtFisJur)
    TxtFisJur.BackColor = &H80000016
End Sub
Private Sub TxtFisjur_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFisjur_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
End Sub
Private Sub TxtFisjur_LostFocus()
    TxtFisJur.BackColor = &H80000005
    If TxtFisJur = "" Then Exit Sub
    If Not (TxtFisJur = "F" Or TxtFisJur = "J") Then
        TxtFisJur.SetFocus
    End If
End Sub
Private Sub TxtEmpresa_GotFocus()
    If TxtEmpresa = "" And TxtCodigo <> "" Then TxtEmpresa = TblWorkEmp("Empresa")
    TxtEmpresa.SelStart = 0
    TxtEmpresa.SelLength = Len(TxtEmpresa)
    TxtEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtEmpresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmpresa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
End Sub
Private Sub TxtEmpresa_LostFocus()
    TxtEmpresa.BackColor = &H80000005
    If TxtEmpresa = "" Then Exit Sub
    MascTip = "##": MascCpo = TxtEmpresa: Mascara: TxtEmpresa = MascRet
    SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        MsgBox "Empresa Não Cadastrada", vbExclamation, "Atenção !!!"
        TxtEmpresa.SetFocus
    Else
        Set TblCons = Nothing
    End If
End Sub
Private Sub TxtIeRg_GotFocus()
    TxtIerg.SelStart = 0
    TxtIerg.SelLength = Len(TxtIerg)
    TxtIerg.BackColor = &H80000016
End Sub
Private Sub TxtIeRg_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtIeRg_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIeRg_LostFocus()
    TxtIerg.BackColor = &H80000005
    If EndEntregaOk = True Then
       Exit Sub
    End If
    If (TxtCep <> "" And TxtFisJur = "J") Or Left(TxtIerg, 1) = "P" Then
        If Left(TxtIerg, 1) = "P" Then
            IEB$ = ""
            For AIE = 1 To Len(TxtIerg)
                If Mid(TxtIerg, AIE, 1) >= "0" And Mid(TxtIerg, AIE, 1) <= "9" Then
                    IEB$ = IEB$ + Mid(TxtIerg, AIE, 1)
                End If
            Next AIE
            TxtIerg = "P-" + Left(IEB$, 8) + "." + Mid(IEB, 9, 1) + "/" + Mid(IEB, 10, 3)
        End If
        SQL = " SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            IeUf = TblCons("Uf")
            IeIns = TxtIerg
            ValidarIE
            If IeInvalido = False Then TxtIerg.SetFocus
        End If
        Set TblCons = Nothing
    Else
        If TxtIerg = "" Then Exit Sub
        If Left(TxtIerg, 1) = "P" And TxtFisJur = "J" Then TxtIerg = "ISENTO"
    End If
End Sub
Private Sub TxtCnpjCpf_GotFocus()
    TxtCnpjCpf.SelStart = 0
    TxtCnpjCpf.SelLength = Len(TxtCnpjCpf)
    TxtCnpjCpf.BackColor = &H80000016
End Sub
Private Sub TxtCnpjCpf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCnpjCpf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
End Sub
Private Sub TxtCnpjCpf_LostFocus()
    If Len(TxtCnpjCpf) > 0 Then
        If Len(RTrim(TxtCnpjCpf)) < 11 Then
            MsgBox "Digite o CGC/CPF completo!", vbCritical + vbDefaultButton1 + vbOKOnly, "Atenção !!!"
            TxtCnpjCpf.SetFocus
            Exit Sub
        End If
        CgcCpo = ""
        For A = 1 To Len(TxtCnpjCpf)
            If Mid(TxtCnpjCpf, A, 1) >= "0" And Mid(TxtCnpjCpf, A, 1) <= "9" Then
                CgcCpo = CgcCpo + Mid(TxtCnpjCpf, A, 1)
            End If
        Next A
        If TxtFisJur = "F" Then
            CgcCpo = Right("000000000000" + CgcCpo, 11)
            TxtCnpjCpf = Mid(CgcCpo, 1, 3) + "." + Mid(CgcCpo, 4, 3) + "." + Mid(CgcCpo, 7, 3) + "-" + Mid(CgcCpo, 10, 2)
        Else
            CgcCpo = Right("0000000000000000" + CgcCpo, 14)
            TxtCnpjCpf = Mid(CgcCpo, 1, 2) + "." + Mid(CgcCpo, 3, 3) + "." + Mid(CgcCpo, 6, 3) + "/" + Mid(CgcCpo, 9, 4) + "-" + Mid(CgcCpo, 13, 2)
        End If
        GetCgcCpf = TxtCnpjCpf
        MsgInvCgcCpf = True
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtCnpjCpf.SetFocus
            Exit Sub
        End If
        If Opcao = "I" Then
            SQL = " SELECT * FROM CadDestinatario WHERE CNPJCPF = " + MSqlStr(TxtCnpjCpf)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                If IsNull(TblCons("NomeFat")) Then
                    Nome = "NOME Não Cadastrado"
                Else
                    Nome = TblCons("NomeFat")
                End If
                MsgBox "CNPJ/CPF JÁ CADASTRADO PARA O Destinatario" + Chr(13) + TblCons("Codigo") + "  " + Nome, vbExclamation, "Atenção !!!"
                Set TblCons = Nothing
                'TxtCNPJCPF.SetFocus
            End If
        End If
    End If
    TxtCnpjCpf.BackColor = &H80000005
End Sub
Private Sub TxtFone1_GotFocus()
    TxtFone1.SelStart = 0
    TxtFone1.SelLength = Len(TxtFone1)
    TxtFone1.BackColor = &H80000016
End Sub
Private Sub TxtFone1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFone1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFone1_LostFocus()
    TxtFone1.BackColor = &H80000005
End Sub
Private Sub TxtFone2_GotFocus()
    TxtFone2.SelStart = 0
    TxtFone2.SelLength = Len(TxtFone2)
    TxtFone2.BackColor = &H80000016
End Sub
Private Sub TxtFone2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFone2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFone2_LostFocus()
    TxtFone2.BackColor = &H80000005
End Sub
Private Sub TxtCelular_GotFocus()
    TxtCelular.SelStart = 0
    TxtCelular.SelLength = Len(TxtCelular)
    TxtCelular.BackColor = &H80000016
End Sub
Private Sub TxtCelular_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCelular_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCelular_LostFocus()
    TxtCelular.BackColor = &H80000005
End Sub
Private Sub TxtFax_GotFocus()
    TxtFax.SelStart = 0
    TxtFax.SelLength = Len(TxtFax)
    TxtFax.BackColor = &H80000016
End Sub
Private Sub TxtFax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFax_LostFocus()
    TxtFax.BackColor = &H80000005
End Sub
Private Sub TxtEmail_GotFocus()
    TxtEMail.SelStart = 0
    TxtEMail.SelLength = Len(TxtEMail)
    TxtEMail.BackColor = &H80000016
End Sub
Private Sub TxtEmail_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmail_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(LCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmail_LostFocus()
    TxtEMail.BackColor = &H80000005
End Sub
Private Sub TxtContacontabil_GotFocus()
    If TxtCodigo <> "" And TxtContaContabil = "" Then TxtContaContabil = "00000"
    TxtContaContabil.SelStart = 0
    TxtContaContabil.SelLength = Len(TxtContaContabil)
    TxtContaContabil.BackColor = &H80000016
End Sub
Private Sub TxtContacontabil_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtContacontabil_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContacontabil_LostFocus()
    TxtContaContabil.BackColor = &H80000005
End Sub
Private Sub TxtCepCob_GotFocus()
    On Error Resume Next
    If TxtCepCob = "" Or Val(TxtCepCob) = 0 Then
        TxtCepCob = TxtCep
        TxtEnderecoCob = TxtEndereco
        TxtNumeroCob = TxtNumero
        TxtBairroCob = TxtBairro
    End If
    MensStatusBar "[F1]-Grid"
    TxtCepCob.SelStart = 0
    TxtCepCob.SelLength = Len(TxtCepCob)
    TxtCepCob.BackColor = &H80000016
End Sub
Private Sub TxtCepCob_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCepCob = ""
        FocoPoint = True
        Set Foco = Me.TxtCepCob
        FrmGridCepPadrao.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCepCob_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCepCob_LostFocus()
    MensStatusBar ""
    If Len(TxtCepCob) <> 0 Then
        MascTip = "########": MascCpo = TxtCepCob: Mascara: TxtCepCob = MascRet
    End If
    DescricaoCepCob
    TxtCepCob.BackColor = &H80000005
End Sub
Private Sub DescricaoCepCob()
    CepPadrao = TxtCepCob: VerCepPadrao
    SQL = " SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCepCob)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCepCobDescricao.Caption = Trim(TblCons("Nome")) + "/" + TblCons("Uf")
        If Not (IsNull(TblCons("Endereco"))) And TxtEnderecoCob = "" Then TxtEnderecoCob = TblCons("Endereco")
        If Not (IsNull(TblCons("Bairro"))) And TxtBairroCob = "" Then TxtBairroCob = TblCons("Bairro")
    Else
        LblCepCobDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtCepCob <> "" Then
                MsgBox "CEP Cobrança Não Cadastrado", vbExclamation, "Atenção !!!"
                If Opcao = "A" Or Opcao = "R" Then TxtCepCob = ""
                TxtCepCob.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEnderecoCob_GotFocus()
    TxtEnderecoCob.SelStart = 0
    TxtEnderecoCob.SelLength = Len(TxtEnderecoCob)
    TxtEnderecoCob.BackColor = &H80000016
End Sub
Private Sub TxtEnderecoCob_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEnderecoCob_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEnderecoCob_LostFocus()
    TxtEnderecoCob.BackColor = &H80000005
End Sub
Private Sub TxtNumeroCob_GotFocus()
    TxtNumeroCob.SelStart = 0
    TxtNumeroCob.SelLength = Len(TxtNumeroCob)
    TxtNumeroCob.BackColor = &H80000016
End Sub
Private Sub TxtNumeroCob_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNumeroCob_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNumeroCob_LostFocus()
    TxtNumeroCob.BackColor = &H80000005
End Sub
Private Sub TxtBairroCob_GotFocus()
    TxtBairroCob.SelStart = 0
    TxtBairroCob.SelLength = Len(TxtBairroCob)
    TxtBairroCob.BackColor = &H80000016
End Sub
Private Sub TxtBairroCob_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBairroCob_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBairroCob_LostFocus()
    TxtBairroCob.BackColor = &H80000005
End Sub
Private Sub TxtCepEntr_GotFocus()
    On Error Resume Next
    If TxtCepEntr = "" Or Val(TxtCepEntr) = 0 Then
        TxtCepEntr = TxtCep
        TxtEnderecoEntr = TxtEndereco
        TxtNumeroEntr = TxtNumero
        TxtBairroEntr = TxtBairro
    End If
    MensStatusBar "[F1]-Grid"
    TxtCepEntr.SelStart = 0
    TxtCepEntr.SelLength = Len(TxtCepEntr)
    TxtCepEntr.BackColor = &H80000016
End Sub
Private Sub TxtCepEntr_Change()
    If Opcao <> "I" Then
        If TxtCepEntr = "" Then
           CmdEndEntrega.Visible = False
        Else
           CmdEndEntrega.Visible = True
        End If
    End If
End Sub
Private Sub TxtCepEntr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCepEntr = ""
        FocoPoint = True
        Set Foco = Me.TxtCepEntr
        FrmGridCepPadrao.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCepEntr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCepEntr_LostFocus()
    MensStatusBar ""
    TxtCepEntr.BackColor = &H80000005
    If EndEntregaOk = True Then
       Exit Sub
    End If
    If Len(TxtCepEntr) <> 0 Then
        MascTip = "########": MascCpo = TxtCepEntr: Mascara: TxtCepEntr = MascRet
    End If
    DescricaoCepEntr
    TxtCepEntr.BackColor = &H80000005
End Sub
Private Sub DescricaoCepEntr()
    If EndEntregaOk = True Then
       EndEntregaOk = False
       Exit Sub
    End If
    CepPadrao = TxtCepEntr: VerCepPadrao
    SQL = " SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCepEntr)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCepEntrDescricao.Caption = Trim(TblCons("Nome")) + "/" + TblCons("Uf")
        If Not IsNull(TblCons("Endereco")) And TxtEnderecoEntr = "" Then TxtEnderecoEntr = TblCons("Endereco")
        If Not IsNull(TblCons("Bairro")) And TxtBairroEntr = "" Then TxtBairroEntr = TblCons("Bairro")
    Else
        LblCepEntrDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtCepEntr <> "" Then
                MsgBox "CEP Entrega Não Cadastrado", vbExclamation, "Atenção !!!"
                If Opcao = "A" Or Opcao = "R" Then TxtCepEntr = ""
                TxtCepEntr.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEnderecoEntr_GotFocus()
    TxtEnderecoEntr.SelStart = 0
    TxtEnderecoEntr.SelLength = Len(TxtEnderecoEntr)
    TxtEnderecoEntr.BackColor = &H80000016
End Sub
Private Sub TxtEnderecoEntr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEnderecoEntr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEnderecoEntr_LostFocus()
    TxtEnderecoEntr.BackColor = &H80000005
End Sub
Private Sub TxtNumeroEntr_GotFocus()
    TxtNumeroEntr.SelStart = 0
    TxtNumeroEntr.SelLength = Len(TxtNumeroEntr)
    TxtNumeroEntr.BackColor = &H80000016
End Sub
Private Sub TxtNumeroEntr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNumeroEntr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNumeroEntr_LostFocus()
    TxtNumeroEntr.BackColor = &H80000005
End Sub
Private Sub TxtBairroEntr_GotFocus()
    TxtBairroEntr.SelStart = 0
    TxtBairroEntr.SelLength = Len(TxtBairroEntr)
    TxtBairroEntr.BackColor = &H80000016
End Sub
Private Sub TxtBairroEntr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBairroEntr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBairroEntr_LostFocus()
    TxtBairroEntr.BackColor = &H80000005
End Sub
Private Sub TxtVinculo_GotFocus()
    If TxtVinculo = "" And TxtCodigo <> "" Then
        TxtVinculo = TxtCodigo
    End If
    MensStatusBar "[F1]-Grid"
    TxtVinculo.SelStart = 0
    TxtVinculo.SelLength = Len(TxtVinculo)
    TxtVinculo.BackColor = &H80000016
End Sub
Private Sub TxtVinculo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtVinculo = ""
        FocoPoint = True
        Set Foco = Me.TxtVinculo
        FrmGridCadDestinatario.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": ListaAssociadoOk = False
    If KeyCode = vbKeyDown Then SendKeys "{TAB}": ListaAssociadoOk = False
End Sub
Private Sub TxtVinculo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtVinculo_LostFocus()
    MensStatusBar ""
    If Len(TxtVinculo) <> 0 Then
        MascTip = "#####": MascCpo = Left(TxtVinculo, 5): Mascara: TxtVinculo = MascRet
        MCalcDacVinculo
        ListaAssociadoOk = False
    End If
    If TxtVinculo <> TxtCodigo Or Opcao = "A" Or Opcao = "R" Then
        DescricaoVinculo
    Else
        LblVinculoDescricao.Caption = TxtNome
    End If
    TxtVinculo.BackColor = &H80000005
End Sub
Private Sub DescricaoVinculo()
    SQL = " SELECT * FROM CadDestinatario WHERE Codigo = " + MSqlStr(TxtVinculo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        If IsNull(TblCons("Nome")) Then
            Nome = TblCons("NomeFat")
        Else
            Nome = TblCons("Nome")
        End If
        LblVinculoDescricao.Caption = Nome
    Else
        LblVinculoDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtVinculo <> "" Then
                MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
                TxtVinculo.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtReferencia_GotFocus()
    If InStr(Trim(LblAssociadoDescricao.Caption), "VENDEDORES DIVERSOS") <> 0 And ListaAssociadoOk = False Then
        AssociadoDiversos
        ListaAssociado.SetFocus
        Exit Sub
    End If
    TxtReferencia.SelStart = 0
    TxtReferencia.SelLength = Len(TxtReferencia)
    TxtReferencia.BackColor = &H80000016
End Sub
Private Sub TxtReferencia_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": ListaAssociadoOk = False
    If KeyCode = vbKeyDown Then SendKeys "{TAB}": ListaAssociadoOk = False
End Sub
Private Sub TxtReferencia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0: SendKeys "{TAB}"
        ListaAssociadoOk = False
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtReferencia_LostFocus()
    TxtReferencia.BackColor = &H80000005
End Sub
Private Sub TxtObservacao_GotFocus()
    TxtObservacao.SelStart = 0
    TxtObservacao.SelLength = Len(TxtObservacao)
    TxtObservacao.BackColor = &H80000016
End Sub
Private Sub TxtObservacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtObservacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtObservacao_LostFocus()
    TxtObservacao.BackColor = &H80000005
End Sub
Private Sub TxtAssociado_GotFocus()
    If TxtCodigo <> "" And TxtAssociado = "" Then TxtAssociado = "0000"
    If ListaAssociado.Visible = True Then
        ListaAssociado.Visible = False
        ListaAssociadoGeral.Visible = False
    End If
    MensStatusBar "[F1]-Grid"
    TxtAssociado.SelStart = 0
    TxtAssociado.SelLength = Len(TxtAssociado)
    TxtAssociado.BackColor = &H80000016
End Sub
Private Sub TxtAssociado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtAssociado = ""
        FocoPoint = True
        Set Foco = Me.TxtAssociado
        Transfer = "": FrmGridCadAssociado.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAssociado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
        AssociadoDiversos
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtAssociado_LostFocus()
    MensStatusBar ""
    If Len(TxtAssociado) <> 0 Then
        MascTip = "####": MascCpo = TxtAssociado: Mascara: TxtAssociado = MascRet
        DescricaoAssociado
    End If
    TxtAssociado.BackColor = &H80000005
End Sub
Private Sub DescricaoAssociado()
    SQL = " SELECT * FROM " + TabelaDestinatarioAssociado + " WHERE Codigo = " + MSqlStr(TxtAssociado)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblAssociadoDescricao.Caption = TblCons("Nome")
        Set TblCons = Nothing
        Exit Sub
    Else
        LblAssociadoDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtAssociado <> "" Then
                MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
                TxtAssociado.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub AssociadoDiversos()
    If InStr(Trim(LblAssociadoDescricao.Caption), "VENDEDORES DIVERSOS") = 0 Then Exit Sub
    If ListaAssociadoOk = True Then Exit Sub
    ListaAssociadoOk = True
    ListaAssociado.Visible = True
    ListaAssociadoGeral.Visible = True
    SQL = " SELECT Associado FROM " + TabelaDestinatarioAssociado + " WHERE Codigo = " + MSqlStr(TxtCodigo) + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ass(Val(TblCons("Associado"))) = True
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    AssociadoDiversosCarrega
    ListaAssociado.SetFocus
End Sub
Private Sub AssociadoDiversosCarrega()
    ListaAssociado.Clear
    For A = 1 To 9999
        If Ass(A) = True Then
            MascTip = "####": MascCpo = A: Mascara
            SQL = " SELECT Codigo,Nome FROM " + TabelaDestinatarioAssociado + " WHERE Codigo = " + MSqlStr(MascRet)
            Set TblConsAssociado = AbreTabela.SqlSELECT(SQL)
            ListaAssociado.AddItem TblConsAssociado("Codigo") + "-" + TblConsAssociado("Nome")
            Set TblConsAssociado = Nothing
        End If
    Next A
    '****************************************************************************************************************************
    SQL = " SELECT Codigo, Nome FROM " + TabelaDestinatarioAssociado + " WHERE Tipo = " + MSqlStr("V") + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    ListaAssociadoGeral.Clear
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        If Val(TblCons("Codigo")) <> 0 Then
            If Ass(Val(TblCons("Codigo"))) = False Then
                ListaAssociadoGeral.AddItem TblCons("Codigo") + "-" + TblCons("Nome")
            End If
        End If
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
End Sub
Private Sub ListaAssociado_DblClick()
    Ass(Val(Mid(ListaAssociado, 1, 4))) = False
    AssociadoDiversosCarrega
End Sub
Private Sub ListaAssociado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        KeyAscii = 0
        TxtAssociado.SetFocus
    End If
End Sub
Private Sub ListaAssociadoGeral_DblClick()
    Ass(Val(Mid(ListaAssociadoGeral, 1, 4))) = True
    AssociadoDiversosCarrega
    ListaAssociado.SetFocus
End Sub
Private Sub ListaAssociadoGeral_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        KeyAscii = 0
        TxtAssociado.SetFocus
    End If
End Sub
Private Sub TxtCondicao1_GotFocus()
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then MensStatusBar "[F1]-Grid"
    If TxtCodigo <> "" And TxtCondicao1 = "" Then TxtCondicao1 = "00"
    TxtCondicao1.SelStart = 0
    TxtCondicao1.SelLength = Len(TxtCondicao1)
    TxtCondicao1.BackColor = &H80000016
End Sub
Private Sub TxtCondicao1_KeyDown(KeyCode As Integer, Shift As Integer)
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtCondicao1 = ""
            FocoPoint = True
            Set Foco = Me.TxtCondicao1
            FrmGridVendaStatus.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCondicao1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
     If KeyAscii = 13 Then
        KeyAscii = 0
         If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
            MascTip = "##": MascCpo = TxtCondicao2: Mascara: TxtCondicao2 = MascRet
            SQL = " SELECT PrazoDias FROM " + TabelaCartCondicao + " WHERE Codigo = " + MSqlStr(TxtCondicao1)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                MascTip = "999999#": MascCpo = TblCons("PrazoDias"): Mascara
                TxtCredito = MascRet
                MsgBox "   " + Trim(MascRet) + "  DIAS", vbApplicationModal, "Status !!!"
            End If
            Set TblCons = Nothing
        End If
        SendKeys "{TAB}"
    End If

    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCondicao1_LostFocus()
    MensStatusBar ""
    If Len(TxtCondicao1) <> 0 Then
        MascTip = "##": MascCpo = TxtCondicao1: Mascara: TxtCondicao1 = MascRet
        DescricaoCondicao1
    End If
    TxtCondicao1.BackColor = &H80000005
End Sub
Private Sub DescricaoCondicao1()
    SQL = " SELECT * FROM " + TabelaCartCondicao + " WHERE Codigo = " + MSqlStr(TxtCondicao1)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        MsgBox "Condição Não Cadastrada", vbExclamation, "Atenção !!!"
        TxtCondicao1.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCondicao2_GotFocus()
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then MensStatusBar "[F1]-Grid"
    If TxtCodigo <> "" And TxtCondicao2 = "" Then TxtCondicao2 = "00"
    TxtCondicao2.SelStart = 0
    TxtCondicao2.SelLength = Len(TxtCondicao2)
    TxtCondicao2.BackColor = &H80000016
End Sub
Private Sub TxtCondicao2_KeyDown(KeyCode As Integer, Shift As Integer)
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtCondicao2 = ""
            FocoPoint = True
            Set Foco = Me.TxtCondicao2
            FrmGridCadClienteTipoLim.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCondicao2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
         If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
            MascTip = "##": MascCpo = TxtCondicao2: Mascara: TxtCondicao2 = MascRet
            SQL = " SELECT * FROM CadClienteTipo WHERE Codigo = " + MSqlStr(TxtCondicao2)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                MascTip = "99999999999#.##": MascCpo = TblCons("Limite"): Mascara
                TxtCredito = MascRet
                MsgBox "R$  " + Trim(MascRet), vbApplicationModal, "Limite !!!"
            End If
            Set TblCons = Nothing
        End If
        SendKeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCondicao2_LostFocus()
    MensStatusBar ""
    If Len(TxtCondicao2) <> 0 Then
        MascTip = "##": MascCpo = TxtCondicao2: Mascara: TxtCondicao2 = MascRet
        DescricaoCondicao2
    End If
    TxtCondicao2.BackColor = &H80000005
End Sub
Private Sub DescricaoCondicao2()
    If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
        SQL = " SELECT * FROM " + TabelaCartCondicao + " WHERE Codigo = " + MSqlStr(TxtCondicao2)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            Set TblCons = Nothing
            MsgBox "Condição Não Cadastrada", vbExclamation, "Atenção !!!"
            TxtCondicao2.SetFocus
        End If
        Set TblCons = Nothing
    Else
        SQL = " SELECT * FROM CadClienteTipo WHERE Codigo = " + MSqlStr(TxtCondicao2)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            Set TblCons = Nothing
            MsgBox "Limite Não Cadastrada", vbExclamation, "Atenção !!!"
            TxtCondicao2.SetFocus
        Else
            MascTip = "99999999999#.##": MascCpo = TblCons("Limite"): Mascara
            TxtCredito = MascRet
            'MsgBox "Limite de R$" + TRIM(MascRet), vbExclamation, "Atenção !!!"
        End If
        Set TblCons = Nothing
    End If
End Sub
Private Sub TxtLocal_GotFocus()
    If TxtCodigo <> "" And TxtLocal = "" Then TxtLocal = "00"
    MensStatusBar "[F1]-Grid"
    TxtLocal.SelStart = 0
    TxtLocal.SelLength = Len(TxtLocal)
    TxtLocal.BackColor = &H80000016
End Sub
Private Sub TxtLocal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtLocal = ""
        FocoPoint = True
        Set Foco = Me.TxtLocal
        Transfer = ""
        FrmGridCadLocCobranca.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLocal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtLocal_LostFocus()
    MensStatusBar ""
    If Len(TxtLocal) <> 0 Then
        MascTip = "##": MascCpo = TxtLocal: Mascara: TxtLocal = MascRet
        DescricaoLocCobranca
    End If
    TxtLocal.BackColor = &H80000005
End Sub
Private Sub DescricaoLocCobranca()
    SQL = " SELECT * FROM CadLocCobranca WHERE Codigo = " + MSqlStr(TxtLocal)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        MsgBox "Local de Cobrança Não Cadastrado", vbExclamation, "Atenção !!!"
        TxtLocal.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtFormaPgto_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtFormaPgto.SelStart = 0
    TxtFormaPgto.SelLength = Len(TxtFormaPgto)
    TxtFormaPgto.BackColor = &H80000016
End Sub
Private Sub TxtFormaPgto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtFormaPgto = ""
        FocoPoint = True
        Set Foco = Me.TxtFormaPgto
        FrmGridFinFecCxTipo.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFormaPgto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtFormaPgto_LostFocus()
    MensStatusBar ""
    If Len(TxtFormaPgto) <> 0 Then
        MascTip = "##": MascCpo = TxtFormaPgto: Mascara: TxtFormaPgto = MascRet
        DescricaoFormaPgto
    End If
    TxtFormaPgto.BackColor = &H80000005
End Sub
Private Sub DescricaoFormaPgto()
    If TxtFormaPgto = "" Then Exit Sub
    SQL = " SELECT * FROM FinFecCxTipo WHERE Codigo = " + MSqlStr(TxtFormaPgto)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        MsgBox "Forma de Pagamento Não Cadastrado", vbExclamation, "Atenção !!!"
        TxtFormaPgto.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtBoleto_DblClick()
    If Trim(TxtBoleto) = "" Then TxtBoleto = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtBoleto) = "X" Then TxtBoleto = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtBoleto_GotFocus()
    TxtBoleto.SelStart = 0
    TxtBoleto.SelLength = Len(TxtBoleto)
    TxtBoleto.BackColor = &H80000016
End Sub
Private Sub TxtBoleto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBoleto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtBoleto_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBoleto_LostFocus()
    TxtBoleto.BackColor = &H80000005
End Sub
Private Sub TxtConceito_GotFocus()
    MensStatusBar "[F1]-Grid"
    If TxtCodigo <> "" And TxtConceito = "" Then TxtConceito = "0"
    TxtConceito.SelStart = 0
    TxtConceito.SelLength = Len(TxtConceito)
    TxtConceito.BackColor = &H80000016
End Sub
Private Sub TxtConceito_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtConceito = ""
        FocoPoint = True
        Set Foco = Me.TxtConceito
        FrmGridVendaConceito.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtConceito_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        If Opcao = "I" Or Opcao = "A" Then
            TxtConceitoAnterior = TxtConceito
        End If
        KeyAscii = 0: SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtConceito_LostFocus()
    MensStatusBar ""
    TxtConceito.BackColor = &H80000005
    DescricaoConceito
End Sub
Private Sub DescricaoConceito()
    If Trim(TxtConceito) = "" Then Exit Sub
    SQL = " SELECT * FROM VendaConceito WHERE Codigo = " + MSqlStr(TxtConceito)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        MsgBox "Conceito Não Cadastrado", vbExclamation, "Atenção !!!"
        TxtConceito.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtRating_GotFocus()
    If TxtCodigo <> "" And TxtRating = "" Then TxtRating = "0"
    TxtRating.SelStart = 0
    TxtRating.SelLength = Len(TxtRating)
    TxtRating.BackColor = &H80000016
End Sub
Private Sub TxtRating_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRating_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRating_LostFocus()
    TxtRating.BackColor = &H80000005
End Sub
Private Sub TxtAtivo_DblClick()
    If Trim(TxtAtivo) = "" Then TxtAtivo = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtAtivo) = "X" Then TxtAtivo = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtAtivo_GotFocus()
    If TxtCodigo <> "" And TxtAtivo = "" Then TxtAtivo = "X"
    TxtAtivo.SelStart = 0
    TxtAtivo.SelLength = Len(TxtAtivo)
    TxtAtivo.BackColor = &H80000016
End Sub
Private Sub TxtAtivo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAtivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtAtivo_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAtivo_LostFocus()
    TxtAtivo.BackColor = &H80000005
    If Not (TxtAtivo = "X" Or TxtAtivo = "") Then TxtAtivo = "X"
End Sub
Private Sub TxtRenovado_GotFocus()
    If (Opcao = "I" Or Opcao = "A" Or Opcao = "R" Or Opcao = "C") And (TxtRenovado = "" Or Val(TxtRenovado) = 0) Then
        TxtRenovado = CStr(TblWorkEmp("Data"))
    End If
    TxtRenovado.SelStart = 0
    TxtRenovado.SelLength = Len(TxtRenovado)
    TxtRenovado.BackColor = &H80000016
End Sub
Private Sub TxtRenovado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRenovado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRenovado_LostFocus()
    TxtRenovado.BackColor = &H80000005
    If Len(TxtRenovado) <> 0 Then
        Set Foco = FrmCadDestinatario.TxtRenovado
        MascTip = "##/##/####": MascCpo = TxtRenovado: Mascara: TxtRenovado = MascRet
    End If
End Sub
Private Sub MCalcDac()
    If Val(TxtCodigo) = 0 Then TxtCodigo = "": Exit Sub
    Calcular = 0: WZA = Left(TxtCodigo, 5)
    For AA = 1 To Len(WZA)
        Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
    Next AA
    DACR = Calcular - Int(Calcular / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
    TxtCodigo = Left(TxtCodigo, 5) + "-" + Right(Str(Calcular), 1)
End Sub
Private Sub MCalcDacVinculo()
    If Val(TxtVinculo) = 0 Then TxtVinculo = "": Exit Sub
    Calcular = 0: WZA = Left(TxtVinculo, 5)
    For AA = 1 To Len(WZA)
        Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
    Next AA
    DACR = Calcular - Int(Calcular / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
    TxtVinculo = Left(TxtVinculo, 5) + "-" + Right(Str(Calcular), 1)
End Sub
Private Sub AJustaDac()
    SQL = " SELECT Codigo FROM CadDestinatario ORDER BY Codigo"
    Set TblCadDestinatario = AbreTabela.SqlSELECT(SQL)
    Screen.MousePointer = 0
    TblCadDestinatario.MoveFirst
    While Not (TblCadDestinatario.EOF)
        CodVel = TblCadDestinatario("Codigo")
        Codigo = Left(TblCadDestinatario("Codigo"), 5)
10
        Calcular = 0: WZA = Codigo
        For AA = 1 To Len(WZA)
            Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
        Next AA
        DACR = Calcular - Int(Calcular / 11) * 11: DACV = 11 - DACR
        If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
        SQL = "UPDATE CadDestinatario SET "
        SQL = SQL + " Codigo = " + MSqlStr(Codigo + "-" + Right(Str(Calcular), 1))
        SQL = SQL + " WHERE Codigo = " + MSqlStr(CodVel)
        AbreTabela.SqlSELECT (SQL)
        On Error GoTo 100
        Me.Caption = CodVel + " " + Codigo + "-" + Right(Str(Calcular), 1)
        TblCadDestinatario.MoveNext
    Wend
    Set TblCadDestinatario = Nothing
    End
100
    Codigo = Codigo + 100
    MascTip = "#####": MascCpo = Codigo: Mascara: Codigo = MascRet
    Resume 10
End Sub
Private Sub Conceito()
    Arq = "F:\Integrado\" + CaminhoOracle + "\Tmp\CliConc.Txt"
    If ArquivExiste(Arq) Then
        Msg = MsgBox("EXISTE CONCEITOS DOS Destinatarios A SEREM" + Chr(13) + Chr(13) + "ATUALIZADOS ATUALIZAR AGORA ???", vbQuestion + vbYesNo + vbDefaultButton1, "Atenção !!!")
        If Msg = vbYes Then
            Screen.MousePointer = vbHourglass
            Titulo = Me.Caption
            Open Arq For Input As #1
            While Not (EOF(1))
                Line Input #1, WW
                Codigo = Mid(WW, 1, 7)
                Conc = Mid(WW, 9, 1)
                If Trim(Conc) <> "" Then
                    SQL = "UPDATE CadDestinatario SET " + Chr(13)
                    SQL = SQL + " Conceito = " + MSqlStr(Conc)
                    SQL = SQL + " WHERE Codigo = " + MSqlStr(Codigo)
                    AbreTabela.SqlSELECT (SQL)
                    Me.Caption = Titulo + "    Codigo:" + Codigo
                End If
            Wend
            Close
            Kill Arq
        End If
        Me.Caption = Titulo
        Screen.MousePointer = 0
    End If
End Sub
Private Sub Rating()
    Arq = CaminhoIntegrado + "Rating\Rating.TXT"
    If Not (ArquivExiste(Arq)) Then
        MsgBox "Não existe o arquivo:" + Arq, vbCritical, "Atenção !!!"
        Exit Sub
    End If
    Msg = MsgBox("IMPORTAR CONCEITOS DO RATING ???", vbQuestion + vbYesNo + vbDefaultButton1, "Atenção !!!")
    If Msg = vbYes Then
        Msg = MsgBox("       Selecione o tipo de analise " + Chr(13) + Chr(13) + "Código  [Sim]              Cnpj [Não]", vbYesNo + vbDefaultButton1, "Atenção !!!")
        If Msg = vbYes Then
            CodigoOk = True
        Else
            CodigoOk = False
        End If
        Screen.MousePointer = vbHourglass
        Open Arq For Input As #1
        While Not (EOF(1))
            Line Input #1, Wz
            Codigo = Mid(Wz, 117, 7)
            Rat = Mid(Wz, 196, 1)
            Cnpj = Mid(Wz, 103, 2) + "." + Mid(Wz, 105, 3) + "." + Mid(Wz, 108, 3)
            SQL = "UPDATE CadDestinatario SET "
            SQL = SQL + " Rating = " + MSqlStr(Rat)
            SQL = SQL + " , " + Chr(13)
            SQL = SQL + " UltimaAlteracao = "
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Date): Mascara
            SQL = SQL + MascRetSql
            SQL = SQL + " WHERE "
            If CodigoOk = True Then
                SQL = SQL + " Codigo = " + MSqlStr(Codigo)
                Me.Caption = Titulo + "    Importando Rating do Codigo : " + Codigo
            Else
                SQL = SQL + " RPAD(CnpjCpf,10) = " + MSqlStr(Cnpj)
                Me.Caption = Titulo + "    Importando Rating do CnpjCpf : " + Cnpj
            End If
            AbreTabela.SqlSELECT (SQL)
        Wend
        Close #1
        Screen.MousePointer = 0
    End If
    Me.Caption = Titulo
    Limpa_Campos
    Ativa_Botao
End Sub
Private Sub ConverteIntegrado()
    Me.Show
    On Error GoTo Erros
    Screen.MousePointer = vbHourglass
    Arquivo.BeginTrans
    Dim CpoMas(99) As String
    Dim CpoTmp(99) As String
    Dim Cp(99) As String
    Arq = "CadCli.Txt"
    Tabela = "CadDestinatario"
    Open "F:\Integrado\" + CaminhoOracle + "\Tmp\" + Arq For Input As #1
    Titulo = FrmCadDestinatario.Caption
    NCpo = 0
    While Not (EOF(1))
        Line Input #1, WW
        If Left(WW, 3) = "---" Then GoTo 100
        NCpo = NCpo + 1
        CpoTmp(NCpo) = Trim(Left(WW, 29))
        CpoMas(NCpo) = Trim(Mid(WW, 30))
    Wend
100
    While Not (EOF(1))
        For A = 1 To NCpo
            Line Input #1, Cp(A)
        Next A
        For A = 1 To NCpo
            For B = 1 To Len(Cp(A))
                If Mid(Cp(A), B, 1) = "'" Then Mid(Cp(A), B, 1) = " "
                If Mid(Cp(A), B, 1) = Chr(34) Then Mid(Cp(A), B, 1) = " "
            Next B
        Next A
        For A = 1 To NCpo
            If Len(Trim(Cp(A))) = 0 Or Trim(UCase(Cp(A))) = "NULL" Then
                Cp(A) = " NULL "
                GoTo 200
            End If
            If Left(CpoMas(A), 1) = "A" Then
                Cp(A) = Left(Cp(A), Val(Mid(CpoMas(A), 2)))
                Cp(A) = MSqlStr(Trim(Cp(A)))
                GoTo 200
            End If
            If CpoMas(A) = "##/##/####" Then
                MascMsg = "Nao": MascTip = "##/##/####": MascCpo = Trim(Cp(A)): Mascara
                Cp(A) = MascRetSql
                GoTo 200
            End If
            MascTip = CpoMas(A): MascCpo = Trim(Cp(A)): Mascara
            Cp(A) = MascRet
            Cp(A) = MSqlStr(Trim(Cp(A)))
            GoTo 200
200
        Next A
        SQL = " INSERT INTO " + Tabela + "(" + Chr(13)
        For A = 1 To NCpo
            If A = NCpo Then
                SQL = SQL + CpoTmp(A) + " )" + Chr(13)
            Else
                SQL = SQL + CpoTmp(A) + " ," + Chr(13)
            End If
        Next A
        SQL = SQL + " VALUES( " + Chr(13)
        For A = 1 To NCpo
            If A = NCpo Then
                SQL = SQL + Cp(A) + " )"
            Else
                SQL = SQL + Cp(A) + " ," + Chr(13)
            End If
        Next A
        AbreTabela.SqlSELECT (SQL)
        FrmCadDestinatario.Caption = Titulo + " Destinatario : " + Cp(2)
    Wend
    Close #1
    Screen.MousePointer = 0
    Arquivo.CommitTrans
    FrmCadDestinatario.Caption = Titulo
    Exit Sub
Erros:
    Arquivo.RollbackTrans
    Close #1
    MsgBox "Erro: " + Chr(13) + Err.Description, vbCritical, "Atenção !!!"
    Screen.MousePointer = 0
End Sub
Private Sub AjustarCep()
    SQL = " SELECT * FROM CadDestinatario "
    SQL = SQL + " ORDER BY Codigo"
    Set TblDestinatario = AbreTabela.SqlSELECT(SQL)
    TblDestinatario.MoveFirst
    While Not (TblDestinatario.EOF)
        Me.Caption = TblDestinatario("Codigo")
        CepPadrao = TblDestinatario("Cep"): VerCepPadrao
        CepPadrao = TblDestinatario("CepCob"): VerCepPadrao
        CepPadrao = TblDestinatario("CepEntr"): VerCepPadrao
        TblDestinatario.MoveNext
    Wend
    Unload Me
End Sub
Private Sub ConverteVendedores()
    Arq = "F:\Integrado\" + CaminhoOracle + "\Tmp\CADCLIV.TXT"
    Open Arq For Input As #1
    Arquivo.BeginTrans
    While Not (EOF(1))
        Line Input #1, WW
        Destinatario = Left(WW, 10)
        Associado = Mid(WW, 30, 10)
        MascTip = "#####": MascCpo = Destinatario: Mascara: TxtCodigo = MascRet
        MCalcDac
        Me.Caption = TxtCodigo
        MascTip = "####": MascCpo = Associado: Mascara: TxtAssociado = MascRet
        SQL = " INSERT INTO " + TabelaDestinatarioAssociado + " (" + Chr(13)
        SQL = SQL + " Codigo, " + Chr(13)
        SQL = SQL + " Associado) " + Chr(13)
        SQL = SQL + " VALUES( " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodigo) + " ," + Chr(13)
        SQL = SQL + MSqlStr(TxtAssociado) + " )"
        AbreTabela.SqlSELECT (SQL)
        TxtCodigo = ""
        TxtAssociado = ""
    Wend
    Close #1
    Arquivo.CommitTrans
    Unload Me
End Sub
Private Sub TestaExistencia()
    Open "C:\Linner\VIDEO" For Input As #1
    Open CaminhoIntegrado + "\NAOTEM.CLI" For Output As #2
    While Not (EOF(1))
        Line Input #1, WW
        SQL = " SELECT Codigo FROM CadDestinatario "
        SQL = SQL + " WHERE Codigo = " + MSqlStr(Left(WW, 7))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            Print #2, WW
        End If
        Set TblCons = Nothing
        Me.Caption = WW
    Wend
    Close
    End
End Sub
Private Sub Vinculo()
    SQL = " SELECT * FROM TEMP ORDER BY CNPJCPF"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        If Left(TblCons("CNPJCPF"), 10) <> "00.000.000" Then
            If Ac <> Left(TblCons("CNPJCPF"), 10) Then
                Me.Caption = TblCons("CODIGO") + "-" + TblCons("NOME")
                SQL = "UPDATE CadDestinatario SET " + Chr(13)
                SQL = SQL + " vinculo = " + MSqlStr(TblCons("Codigo"))
                SQL = SQL + " WHERE  " + Chr(13)
                SQL = SQL + " lpad(cnpjcpf,10) = " + MSqlStr(Left(TblCons("CNPJCPF"), 10))
                AbreTabela.SqlSELECT (SQL)
                Ac = Left(TblCons("CNPJCPF"), 10)
            End If
        End If
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    End
End Sub
Private Sub GeraDac()
    Open "F:\Dac.Txt" For Output As #1
    For A = 50001 To 50200
        WZA = MFormat(A, "#####")
        Calcular = 0
        For AA = 1 To Len(WZA)
            Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
        Next AA
        DACR = Calcular - Int(Calcular / 11) * 11: DACV = 11 - DACR
        If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
        Print #1, WZA + "-" + CStr(Calcular)
    Next A
    Close
    End
End Sub
Private Sub ImportarFornecedor()
        '************************************************************************************************************************
         Me.Show: DoEvents
         '************************************************************************************************************************
         Screen.MousePointer = vbHourglass
         '************************************************************************************************************************
         Arquivo.BeginTrans
         '************************************************************************************************************************
         SQL = " SELECT * FROM CadFornecedor" + Chr(13)
         SQL = SQL + " ORDER BY Codigo"
         Set TblFornecedor = AbreTabela.SqlSELECT(SQL)
         TblFornecedor.MoveFirst
         Titulo = Me.Caption
         While Not (TblFornecedor.EOF)
             SQL = " SELECT Codigo FROM CadDestinatario "
             SQL = SQL + " WHERE Codigo = " + MSqlStr(TblFornecedor("Codigo"))
             Set TblDestinatario = AbreTabela.SqlSELECT(SQL)
             If TblDestinatario.EOF Then
                 '****************************************************************************************************************
                 CepPadrao = TblFornecedor("Cep"): VerCepPadrao
                 SQL = " INSERT INTO CadDestinatario (" + Chr(13)
                 SQL = SQL + " Codigo ," + Chr(13)
                 SQL = SQL + " Nome ," + Chr(13)
                 SQL = SQL + " NomeFat ," + Chr(13)
                 SQL = SQL + " Tipo ," + Chr(13)
                 SQL = SQL + " Cep ," + Chr(13)
                 SQL = SQL + " Endereco ," + Chr(13)
                 SQL = SQL + " Numero ," + Chr(13)
                 SQL = SQL + " Bairro ," + Chr(13)
                 SQL = SQL + " FisJur ," + Chr(13)
                 SQL = SQL + " IERG, " + Chr(13)
                 SQL = SQL + " CNPJCPF, " + Chr(13)
                 SQL = SQL + " Fone1, " + Chr(13)
                 SQL = SQL + " Fone2, " + Chr(13)
                 SQL = SQL + " Celular, " + Chr(13)
                 SQL = SQL + " Fax, " + Chr(13)
                 SQL = SQL + " EMail, " + Chr(13)
                 SQL = SQL + " ContaContabil, " + Chr(13)
                 SQL = SQL + " CepCob ," + Chr(13)
                 SQL = SQL + " EnderecoCob ," + Chr(13)
                 SQL = SQL + " NumeroCob ," + Chr(13)
                 SQL = SQL + " BairroCob ," + Chr(13)
                 SQL = SQL + " CepEntr ," + Chr(13)
                 SQL = SQL + " EnderecoEntr ," + Chr(13)
                 SQL = SQL + " NumeroEntr ," + Chr(13)
                 SQL = SQL + " BairroEntr ," + Chr(13)
                 SQL = SQL + " Vinculo ," + Chr(13)
                 SQL = SQL + " Referencia ," + Chr(13)
                 SQL = SQL + " Observacao, " + Chr(13)
                 SQL = SQL + " Associado , " + Chr(13)
                 SQL = SQL + " Condicao1 , " + Chr(13)
                 SQL = SQL + " Condicao2 , " + Chr(13)
                 SQL = SQL + " Local , " + Chr(13)
                 SQL = SQL + " Boleto , " + Chr(13)
                 SQL = SQL + " Conceito, " + Chr(13)
                 SQL = SQL + " Ativo, " + Chr(13)
                 SQL = SQL + " Renovado, " + Chr(13)
                 SQL = SQL + " Empresa, " + Chr(13)
                 SQL = SQL + " Cadastro, " + Chr(13)
                 SQL = SQL + " Rating, " + Chr(13)
                 SQL = SQL + " UltimaAlteracao) " + Chr(13)
                 SQL = SQL + " VALUES( " + Chr(13)
                 SQL = SQL + MSqlStr(TblFornecedor("Codigo")) + "," + Chr(13)                                                      'CODIGO
                 SQL = SQL + MSqlStr(TblFornecedor("Nome")) + "," + Chr(13)                                                        'NOME
                 SQL = SQL + MSqlStr(TblFornecedor("Razao")) + "," + Chr(13)                                                       'NOMEFAT
                 SQL = SQL + MSqlStr(TblFornecedor("Tipo")) + "," + Chr(13)                                                        'NOMEFAT
                 SQL = SQL + MSqlStr(TblFornecedor("Cep")) + "," + Chr(13)                                                         'CEP
                 SQL = SQL + MSqlStr(TblFornecedor("Endereco")) + "," + Chr(13)                                                    'ENDERECO
                 SQL = SQL + MSqlStr(TblFornecedor("Numero")) + "," + Chr(13)                                                      'NUMERO
                 SQL = SQL + MSqlStr(Left(TblFornecedor("Bairro"), 40)) + "," + Chr(13)                                            'BAIRRO
                 SQL = SQL + MSqlStr(TblFornecedor("FisJur")) + "," + Chr(13)                                                      'FISJUR
                 SQL = SQL + MSqlStr(TblFornecedor("IeRg")) + "," + Chr(13)                                                        'IERG
                 SQL = SQL + MSqlStr(TblFornecedor("CnpjCpf")) + "," + Chr(13)                                                     'CNPJCPF
                 SQL = SQL + MSqlStr(TblFornecedor("Fone1")) + "," + Chr(13)                                                       'FONE1
                 SQL = SQL + MSqlStr(TblFornecedor("Fone2")) + "," + Chr(13)                                                       'FONE2
                 SQL = SQL + MSqlStr(TblFornecedor("Celular")) + "," + Chr(13)                                                     'CELULAR
                 SQL = SQL + MSqlStr(TblFornecedor("Fax")) + "," + Chr(13)                                                         'FAX
                 SQL = SQL + MSqlStr(TblFornecedor("Email")) + "," + Chr(13)                                                       'EMAIL
                 SQL = SQL + MSqlStr(" ") + "," + Chr(13)                                                                          'CONTACONTABIL
                 SQL = SQL + MSqlStr(TblFornecedor("Cep")) + "," + Chr(13)                                                         'CEPCOB
                 SQL = SQL + MSqlStr(TblFornecedor("Endereco")) + "," + Chr(13)                                                    'ENDERECOCOB
                 SQL = SQL + MSqlStr(TblFornecedor("Numero")) + "," + Chr(13)                                                      'NUMEROCOB
                 SQL = SQL + MSqlStr(Left(TblFornecedor("Bairro"), 40)) + "," + Chr(13)                                            'BAIRROCOB
                 SQL = SQL + MSqlStr(TblFornecedor("Cep")) + "," + Chr(13)                                                         'CEPENT
                 SQL = SQL + MSqlStr(TblFornecedor("Endereco")) + "," + Chr(13)                                                    'ENDERECOENT
                 SQL = SQL + MSqlStr(TblFornecedor("Numero")) + "," + Chr(13)                                                      'NUMEROENT
                 SQL = SQL + MSqlStr(Left(TblFornecedor("Bairro"), 40)) + "," + Chr(13)                                            'BAIRROENT
                 SQL = SQL + MSqlStr(TblFornecedor("Vinculo")) + "," + Chr(13)                                                     'VINCULO
                 SQL = SQL + MSqlStr(" ") + "," + Chr(13)                                                                          'REFERENCIA
                 SQL = SQL + MSqlStr(" ") + "," + Chr(13)                                                                          'OBSERVACAO
                 SQL = SQL + MSqlStr("0000") + "," + Chr(13)                                                                       'ASSOCIADO
                 SQL = SQL + MSqlStr("00") + "," + Chr(13)                                                                         'CONDICAO1
                 SQL = SQL + MSqlStr("00") + "," + Chr(13)                                                                         'CONDICAO2
                 SQL = SQL + MSqlStr("00") + "," + Chr(13)                                                                         'LOCAL
                 SQL = SQL + MSqlStr(" ") + "," + Chr(13)                                                                          'BOLETO
                 SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                          'CONCEITO
                 If TblFornecedor("Ativo") = "X" Then
                     SQL = SQL + MSqlStr("X") + ", " + Chr(13)                                                                     'ATIVO
                 Else
                     SQL = SQL + " NULL, " + Chr(13)
                 End If
                 MascMsg = "Nao": MascTip = "##/##/####": MascCpo = Format(Date, ddmmyy): Mascara
                 SQL = SQL + MascRetSql + " , " + Chr(13)                                                                          'RENOVADO
                 SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " , " + Chr(13)                                                      'EMPRESA
                 MascMsg = "Nao": MascTip = "##/##/####": MascCpo = Format(Date, ddmmyy): Mascara
                 SQL = SQL + MascRetSql + " , " + Chr(13)                                                                          'CADASTRO
                 SQL = SQL + MSqlStr("A") + " , " + Chr(13)                                                                        'RATING
                 MascMsg = "Nao": MascTip = "##/##/####": MascCpo = Format(Date, ddmmyy): Mascara
                 SQL = SQL + MascRetSql
                 SQL = SQL + " ) "
                 AbreTabela.SqlSELECT (SQL)
                 '******************************************************************************************************************************************************************************
                 Me.Caption = "Lendo Fornecedor : " + TblFornecedor("Codigo") + "     Incluindo Destinatario " + TblFornecedor("Codigo"): DoEvents
                 '******************************************************************************************************************************************************************************
             Else
                 '******************************************************************************************************************************************************************************
                 CepPadrao = TblFornecedor("Cep"): VerCepPadrao
                 SQL = "UPDATE CadDestinatario SET " + Chr(13)
                 SQL = SQL + " Codigo = " + MSqlStr(TblFornecedor("Codigo")) + ", " + Chr(13)                                      'CODIGO
                 SQL = SQL + " Tipo = " + MSqlStr(TblFornecedor("Tipo")) + ", " + Chr(13)                                          'TIPO
                 SQL = SQL + " Nome = " + MSqlStr(TblFornecedor("Nome")) + "," + Chr(13)                                           'NOME
                 SQL = SQL + " NomeFat = " + MSqlStr(TblFornecedor("Razao")) + "," + Chr(13)                                       'NOMEFAT
                 If TblFornecedor("Ativo") = "X" Then
                     SQL = SQL + " Ativo = " + MSqlStr("X") + ", " + Chr(13)                                                       'ATIVO
                 Else
                     SQL = SQL + " Ativo = NULL, " + Chr(13)
                 End If
                 SQL = SQL + " Cep = " + MSqlStr(TblFornecedor("Cep")) + "," + Chr(13)                                             'CEP
                 SQL = SQL + " Endereco = " + MSqlStr(TblFornecedor("Endereco")) + "," + Chr(13)                                   'ENDERECO
                 SQL = SQL + " Numero = " + MSqlStr(TblFornecedor("Numero")) + "," + Chr(13)                                       'NUMERO
                 SQL = SQL + " Bairro = " + MSqlStr(Left(TblFornecedor("Bairro"), 40)) + "," + Chr(13)                             'BAIRRO
                 SQL = SQL + " Vinculo = " + MSqlStr(TblFornecedor("Vinculo")) + "," + Chr(13)                                     'VINCULO
                 SQL = SQL + " FisJur = " + MSqlStr(TblFornecedor("FisJur")) + "," + Chr(13)                                       'FISJUR
                 SQL = SQL + " IeRg = " + MSqlStr(TblFornecedor("IeRg")) + "," + Chr(13)                                           'IERG
                 SQL = SQL + " CnpjCpf = " + MSqlStr(TblFornecedor("CnpjCpf")) + "," + Chr(13)                                     'CNPJCPF
                 SQL = SQL + " Fone1 = " + MSqlStr(TblFornecedor("Fone1")) + "," + Chr(13)                                         'FONE1
                 SQL = SQL + " Fone2 = " + MSqlStr(TblFornecedor("Fone2")) + "," + Chr(13)                                         'FONE2
                 SQL = SQL + " Celular = " + MSqlStr(TblFornecedor("Celular")) + "," + Chr(13)                                     'CELULAR
                 SQL = SQL + " Fax = " + MSqlStr(TblFornecedor("Fax")) + "," + Chr(13)                                             'FAX
                 SQL = SQL + " Email = " + MSqlStr(TblFornecedor("Email")) + Chr(13)
                 SQL = SQL + " WHERE " + "Codigo = " + MSqlStr(TblFornecedor("Codigo"))
                 AbreTabela.SqlSELECT (SQL)
                 '******************************************************************************************************************************************************************************
                 Me.Caption = "Lendo Fornecedor : " + TblFornecedor("Codigo") + "     Alterando Destinatario " + TblFornecedor("Codigo"): DoEvents
                 '******************************************************************************************************************************************************************************
             End If
             TblFornecedor.MoveNext
         Wend
         Me.Caption = Titulo
         Arquivo.CommitTrans
         Screen.MousePointer = 0
End Sub
Private Sub ImportarFuncionario()
        '************************************************************************************************************************
         Me.Show: DoEvents
         '************************************************************************************************************************
         Screen.MousePointer = vbHourglass
         '************************************************************************************************************************
         Arquivo.BeginTrans
         '************************************************************************************************************************
         SQL = " SELECT * FROM FpgCadFuncionario WHERE Rescisao IS NULL "
         SQL = SQL + " ORDER BY Chapa"
         Set TblFuncionario = AbreTabela.SqlSELECT(SQL)
         If Not (TblFuncionario.EOF) Then
            TblFuncionario.MoveFirst
            Titulo = Me.Caption
            While Not (TblFuncionario.EOF)
                SQL = " SELECT Codigo FROM CadDestinatario "
                SQL = SQL + " WHERE CNPJCPF = " + MSqlStr(TblFuncionario("CPF"))
                Set TblDestinatario = AbreTabela.SqlSELECT(SQL)
                If TblDestinatario.EOF Then
                    '****************************************************************************************************************
                    Codigo = PSqlCodDisp("CadDestinatario", , "50000-0")
                    '****************************************************************************************************************
                    CepPadrao = TblFuncionario("Cep"): VerCepPadrao
                    SQL = " INSERT INTO CadDestinatario (" + Chr(13)
                    SQL = SQL + " Codigo ," + Chr(13)
                    SQL = SQL + " Nome ," + Chr(13)
                    SQL = SQL + " NomeFat ," + Chr(13)
                    SQL = SQL + " Tipo ," + Chr(13)
                    SQL = SQL + " Cep ," + Chr(13)
                    SQL = SQL + " Endereco ," + Chr(13)
                    SQL = SQL + " Numero ," + Chr(13)
                    SQL = SQL + " Bairro ," + Chr(13)
                    SQL = SQL + " FisJur ," + Chr(13)
                    SQL = SQL + " IERG, " + Chr(13)
                    SQL = SQL + " CNPJCPF, " + Chr(13)
                    SQL = SQL + " Fone1, " + Chr(13)
                    SQL = SQL + " Fone2, " + Chr(13)
                    SQL = SQL + " Celular, " + Chr(13)
                    SQL = SQL + " Fax, " + Chr(13)
                    SQL = SQL + " EMail, " + Chr(13)
                    SQL = SQL + " ContaContabil, " + Chr(13)
                    SQL = SQL + " CepCob ," + Chr(13)
                    SQL = SQL + " EnderecoCob ," + Chr(13)
                    SQL = SQL + " NumeroCob ," + Chr(13)
                    SQL = SQL + " BairroCob ," + Chr(13)
                    SQL = SQL + " CepEntr ," + Chr(13)
                    SQL = SQL + " EnderecoEntr ," + Chr(13)
                    SQL = SQL + " NumeroEntr ," + Chr(13)
                    SQL = SQL + " BairroEntr ," + Chr(13)
                    SQL = SQL + " Vinculo ," + Chr(13)
                    SQL = SQL + " Referencia ," + Chr(13)
                    SQL = SQL + " Observacao, " + Chr(13)
                    SQL = SQL + " Associado , " + Chr(13)
                    SQL = SQL + " Condicao1 , " + Chr(13)
                    SQL = SQL + " Condicao2 , " + Chr(13)
                    SQL = SQL + " Local , " + Chr(13)
                    SQL = SQL + " Boleto , " + Chr(13)
                    SQL = SQL + " Conceito, " + Chr(13)
                    SQL = SQL + " Ativo, " + Chr(13)
                    SQL = SQL + " Renovado, " + Chr(13)
                    SQL = SQL + " Empresa, " + Chr(13)
                    SQL = SQL + " Cadastro, " + Chr(13)
                    SQL = SQL + " Rating, " + Chr(13)
                    SQL = SQL + " UltimaAlteracao) " + Chr(13)
                    SQL = SQL + " VALUES( " + Chr(13)
                    SQL = SQL + MSqlStr(Codigo) + "," + Chr(13)                                                                      'CODIGO
                    SQL = SQL + MSqlStr(Left(TblFuncionario("Nome"), 30)) + "," + Chr(13)                                            'NOME
                    SQL = SQL + MSqlStr(TblFuncionario("Nome")) + "," + Chr(13)                                                      'NOMEFAT
                    SQL = SQL + MSqlStr("10") + ", " + Chr(13)                                                                       'TIPO
                    SQL = SQL + MSqlStr(TblFuncionario("Cep")) + "," + Chr(13)                                                       'CEP
                    SQL = SQL + MSqlStr(TblFuncionario("Endereco")) + "," + Chr(13)                                                  'ENDERECO
                    SQL = SQL + MSqlStr(TblFuncionario("EnderecoNum")) + "," + Chr(13)                                               'NUMERO
                    SQL = SQL + MSqlStr(Left(TblFuncionario("EnderecoBairro"), 40)) + "," + Chr(13)                                  'BAIRRO
                    SQL = SQL + MSqlStr("F") + "," + Chr(13)                                                                         'FISJUR
                    SQL = SQL + MSqlStr("ISENTO") + "," + Chr(13)                                                                    'IERG
                    SQL = SQL + MSqlStr(TblFuncionario("Cpf")) + "," + Chr(13)                                                       'CNPJCPF
                    SQL = SQL + MSqlStr(TblFuncionario("EnderecoTelefone")) + "," + Chr(13)                                          'FONE1
                    SQL = SQL + MSqlStr("") + "," + Chr(13)                                                                          'FONE2
                    SQL = SQL + MSqlStr("") + "," + Chr(13)                                                                          'CELULAR
                    SQL = SQL + MSqlStr("") + "," + Chr(13)                                                                          'FAX
                    SQL = SQL + MSqlStr("") + "," + Chr(13)                                                                          'EMAIL
                    SQL = SQL + MSqlStr(" ") + "," + Chr(13)                                                                         'CONTACONTABIL
                    SQL = SQL + MSqlStr(TblFuncionario("Cep")) + "," + Chr(13)                                                       'CEPCOB
                    SQL = SQL + MSqlStr(TblFuncionario("Endereco")) + "," + Chr(13)                                                  'ENDERECOCOB
                    SQL = SQL + MSqlStr(TblFuncionario("EnderecoNum")) + "," + Chr(13)                                               'NUMEROCOB
                    SQL = SQL + MSqlStr(Left(TblFuncionario("EnderecoBairro"), 40)) + "," + Chr(13)                                  'BAIRROCOB
                    SQL = SQL + MSqlStr(TblFuncionario("Cep")) + "," + Chr(13)                                                       'CEPENT
                    SQL = SQL + MSqlStr(TblFuncionario("Endereco")) + "," + Chr(13)                                                  'ENDERECOENT
                    SQL = SQL + MSqlStr(TblFuncionario("EnderecoNum")) + "," + Chr(13)                                               'NUMEROENT
                    SQL = SQL + MSqlStr(Left(TblFuncionario("EnderecoBairro"), 40)) + "," + Chr(13)                                  'BAIRROENT
                    SQL = SQL + MSqlStr(Codigo) + "," + Chr(13)                                                                      'VINCULO
                    SQL = SQL + MSqlStr(" ") + "," + Chr(13)                                                                         'REFERENCIA
                    SQL = SQL + MSqlStr(" ") + "," + Chr(13)                                                                         'OBSERVACAO
                    SQL = SQL + MSqlStr("0000") + "," + Chr(13)                                                                      'ASSOCIADO
                    SQL = SQL + MSqlStr("00") + "," + Chr(13)                                                                        'CONDICAO1
                    SQL = SQL + MSqlStr("00") + "," + Chr(13)                                                                        'CONDICAO2
                    SQL = SQL + MSqlStr("00") + "," + Chr(13)                                                                        'LOCAL
                    SQL = SQL + MSqlStr(" ") + "," + Chr(13)                                                                         'BOLETO
                    SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'CONCEITO
                    SQL = SQL + MSqlStr("X") + ", " + Chr(13)                                                                        'ATIVO
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = Format(Date, ddmmyy): Mascara
                    SQL = SQL + MascRetSql + " , " + Chr(13)                                                                         'RENOVADO
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " , " + Chr(13)                                                     'EMPRESA
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = Format(Date, ddmmyy): Mascara
                    SQL = SQL + MascRetSql + " , " + Chr(13)                                                                         'CADASTRO
                    SQL = SQL + MSqlStr("A") + " , " + Chr(13)                                                                       'RATING
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = Format(Date, ddmmyy): Mascara
                    SQL = SQL + MascRetSql
                    SQL = SQL + " ) "
                    AbreTabela.SqlSELECT (SQL)
                    '******************************************************************************************************************************************************************************
                    Me.Caption = "Lendo Funcionario : " + TblFuncionario("Chapa") + "     Incluindo Destinatario " + Codigo: DoEvents
                    '******************************************************************************************************************************************************************************
                Else
                    '******************************************************************************************************************************************************************************
                    CepPadrao = TblFuncionario("Cep"): VerCepPadrao
                    SQL = "UPDATE CadDestinatario SET " + Chr(13)
                    SQL = SQL + " Nome = " + MSqlStr(Left(TblFuncionario("Nome"), 30)) + "," + Chr(13)                                 'NOME
                    SQL = SQL + " NomeFat = " + MSqlStr(TblFuncionario("Nome")) + "," + Chr(13)                                        'NOMEFAT
                    SQL = SQL + " Ativo = " + MSqlStr("X") + ", " + Chr(13)                                                            'ATIVO
                    SQL = SQL + " Cep = " + MSqlStr(TblFuncionario("Cep")) + "," + Chr(13)                                             'CEP
                    SQL = SQL + " Endereco = " + MSqlStr(TblFuncionario("Endereco")) + "," + Chr(13)                                   'ENDERECO
                    SQL = SQL + " Numero = " + MSqlStr(TblFuncionario("EnderecoNum")) + "," + Chr(13)                                  'NUMERO
                    SQL = SQL + " Bairro = " + MSqlStr(Left(TblFuncionario("EnderecoBairro"), 40)) + "," + Chr(13)                     'BAIRRO
                    SQL = SQL + " Vinculo = " + MSqlStr(TblDestinatario("Codigo")) + "," + Chr(13)                                     'VINCULO
                    SQL = SQL + " FisJur = " + MSqlStr("F") + "," + Chr(13)                                                            'FISJUR
                    SQL = SQL + " IeRg = " + MSqlStr("ISENTO") + "," + Chr(13)                                                         'IERG
                    SQL = SQL + " CnpjCpf = " + MSqlStr(TblFuncionario("Cpf")) + "," + Chr(13)                                         'CNPJCPF
                    SQL = SQL + " Fone1 = " + MSqlStr(TblFuncionario("EnderecoTelefone")) + "," + Chr(13)                              'FONE1
                    SQL = SQL + " UltimaAlteracao = " + MSqlDat(Date) + Chr(13)
                    SQL = SQL + " WHERE " + "Codigo = " + MSqlStr(TblDestinatario("Codigo"))
                    AbreTabela.SqlSELECT (SQL)
                    '******************************************************************************************************************************************************************************
                    Me.Caption = "Lendo Funcionario : " + TblFuncionario("Chapa") + "     Alterando Destinatario " + TblDestinatario("Codigo"): DoEvents
                    '******************************************************************************************************************************************************************************
                End If
                TblFuncionario.MoveNext
            Wend
         End If
         Set TblFuncionario = Nothing
         Me.Caption = Titulo
         Arquivo.CommitTrans
         Screen.MousePointer = 0
End Sub
Private Sub ExportarCobranca()
     Screen.MousePointer = vbHourglass
     '****************************************************************************************************************************
     SQL = " SELECT ROWID,Nome,Empresa,Cep,Endereco,Numero,Bairro,Fone1,Condicao2,Cadastro FROM CadDestinatario WHERE Codigo = " + MSqlStr(TxtCodigo)
     Set TblConsDes = AbreTabela.SqlSELECT(SQL)
     '****************************************************************************************************************************
     CodigoDes = TxtCodigo
     EmpresaBase = TxtEmpresa
     CnpjCpfDes = MFormat(MLimpaCpo(TxtCnpjCpf, 20, True), "{##############}")
     If CnpjCpfDes <> "00000000000000" Then
         CartaoCli = "0000000"
         CnpjCpfCli = "00000000000000"
         CartaoTipo = "00"
         '************************************************************************************************************************
         SQL = " SELECT Cartao,CgcCpf,Tipo FROM  CadCliente WHERE CgcCpf = " + MSqlStr(CnpjCpfDes)
         Set TblConsCli = AbreTabela.SqlSELECT(SQL)
         If Not (TblConsCli.EOF) Then CartaoOk = True: CartaoCli = TblConsCli("Cartao"): CnpjCpfCli = TblConsCli("CgcCpf"): CartaoTipo = TblConsCli("Tipo")
         Set TblConsCli = Nothing
         '************************************************************************************************************************
         SQL = " SELECT Cartao,CgcCpf,Tipo FROM  CadCliente WHERE CgcCpf = " + MSqlStr(CnpjCpfDes)
         Set TblConsCli = AbreTabela.SqlSELECT(SQL)
         If Not (TblConsCli.EOF) Then
           CartaoOk = True
           CartaoCli = TblConsCli("Cartao")
           CnpjCpfCli = TblConsCli("CgcCpf")
           CartaoTipo = TblConsCli("Tipo")
         End If
         Set TblConsCli = Nothing
         '************************************************************************************************************************
         If CartaoOk = False Then
             CartaoDes = PSqlRegSeq("CadCliente")
             SQL = "UPDATE CadDestinatario SET " + Chr(13)
             SQL = SQL + " Observacao = " + MSqlStr("SISTEMA COBRANÇA - CARTÃO NUM :" + CartaoDes)
             SQL = SQL + " WHERE ROWID = " + MSqlStr(TblConsDes("ROWID"))
             AbreTabela.SqlSELECT (SQL)
             '********************************************************************************************************************
             SQL = " INSERT INTO CadCliente(" + Chr(13)
             SQL = SQL + " Cartao , " + Chr(13)
             SQL = SQL + " CgcCpf , " + Chr(13)
             SQL = SQL + " Cep , " + Chr(13)
             SQL = SQL + " Nome , " + Chr(13)
             SQL = SQL + " Endereco , " + Chr(13)
             SQL = SQL + " Numero , " + Chr(13)
             SQL = SQL + " Bairro, " + Chr(13)
             SQL = SQL + " Fone , " + Chr(13)
             SQL = SQL + " Loja , " + Chr(13)
             SQL = SQL + " CartaoAtivo , " + Chr(13)
             SQL = SQL + " Tipo , " + Chr(13)
             SQL = SQL + " Observacao , " + Chr(13)
             SQL = SQL + " Inclusao, " + Chr(13)
             SQL = SQL + " UltimaAlteracao) " + Chr(13)
             SQL = SQL + " VALUES( " + Chr(13)
             SQL = SQL + MSqlStr(CartaoDes) + " ," + Chr(13)
             SQL = SQL + MSqlStr(CnpjCpfDes) + " ," + Chr(13)
             SQL = SQL + MSqlStr(TblConsDes("Cep")) + " ," + Chr(13)
             SQL = SQL + MSqlStr(TblConsDes("Nome")) + " ," + Chr(13)
             SQL = SQL + MSqlStr(MNull(TblConsDes("Endereco"))) + " ," + Chr(13)
             SQL = SQL + MSqlStr(MNull(TblConsDes("Numero"))) + " ," + Chr(13)
             SQL = SQL + MSqlStr(MNull(TblConsDes("Bairro"))) + " ," + Chr(13)
             SQL = SQL + MSqlStr(MNull(TblConsDes("Fone1"))) + " ," + Chr(13)
             SQL = SQL + MSqlStr(TblConsDes("Empresa")) + " ," + Chr(13)
             SQL = SQL + MSqlStr("X") + " ," + Chr(13)
             SQL = SQL + MSqlStr(TblConsDes("Condicao2")) + " ," + Chr(13)
             SQL = SQL + MSqlStr("CLIENTE INCLUIDO PELO SISTEMA DE CARTEIRA - CODIGO : " + CodigoDes) + " ," + Chr(13)
             SQL = SQL + MSqlDat(TblConsDes("Cadastro")) + " ," + Chr(13)
             SQL = SQL + MSqlDat(Format(Date, "DD/MM/YYYY")) + " )"
             AbreTabela.SqlSELECT (SQL)
             '********************************************************************************************************************
             CartaoOk = True
             CnpjCpfCli = CnpjCpfDes
             CartaoCli = CartaoDes
             CartaoTipo = TblConsDes("Condicao2")
             '********************************************************************************************************************
         End If
         If CartaoOk = True And CnpjCpfDes = CnpjCpfCli Then
             SQL = "UPDATE CadDestinatario SET " + Chr(13)
             SQL = SQL + " Observacao = " + MSqlStr("SISTEMA COBRANÇA - CARTÃO NUM :" + CartaoCli) + " ," + Chr(13)
             SQL = SQL + " Condicao2 = " + MSqlStr(CartaoTipo) + Chr(13)
             SQL = SQL + " WHERE " + Chr(13)
             SQL = SQL + " ROWID = " + MSqlStr(TblConsDes("ROWID"))
             AbreTabela.SqlSELECT (SQL)
             '********************************************************************************************************************
             SQL = "UPDATE CadCliente SET " + Chr(13)
             SQL = SQL + " Nome = " + MSqlStr(TblConsDes("Nome")) + " ," + Chr(13)
             SQL = SQL + " CartaoAtivo = " + MSqlStr("X") + " ," + Chr(13)
             SQL = SQL + " Loja = " + MSqlStr(MNull(TblConsDes("Empresa"))) + " ," + Chr(13)
             SQL = SQL + " Tipo = " + MSqlStr(TblConsDes("Condicao2")) + " ," + Chr(13)
             SQL = SQL + " Endereco = " + MSqlStr(MNull(TblConsDes("Endereco"))) + " ," + Chr(13)
             SQL = SQL + " Numero = " + MSqlStr(MNull(TblConsDes("Numero"))) + " ," + Chr(13)
             SQL = SQL + " Bairro = " + MSqlStr(MNull(TblConsDes("Bairro"))) + " ," + Chr(13)
             SQL = SQL + " Fone = " + MSqlStr(MNull(TblConsDes("Fone1"))) + " ," + Chr(13)
             SQL = SQL + " Observacao = " + MSqlStr("SISTEMA DE CARTEIRA - CODIGO : " + CodigoDes) + " " + Chr(13)
             SQL = SQL + " WHERE " + Chr(13)
             SQL = SQL + " Cartao = " + MSqlStr(CartaoCli)
             AbreTabela.SqlSELECT (SQL)
             Okk = True
         Else
             '********************************************************************************************************************
             SQL = " SELECT Cartao FROM  CadCliente WHERE CgcCpf = " + MSqlStr(CnpjCpfDes)
             Set TblConsCli = AbreTabela.SqlSELECT(SQL)
             If Not (TblConsCli.EOF) Then
                 '****************************************************************************************************************
                 CartaoOk = True
                 CnpjCpfCli = CnpjCpfDes
                 CartaoCli = TblConsCli("Cartao")
                 CartaoDes = CartaoCli
                 '****************************************************************************************************************
                 SQL = "UPDATE CadDestinatario SET " + Chr(13)
                 SQL = SQL + " Observacao = " + MSqlStr("SISTEMA COBRANÇA - CARTÃO NUM :" + CartaoCli) + Chr(13)
                 SQL = SQL + " WHERE " + Chr(13)
                 SQL = SQL + " ROWID = " + MSqlStr(TblConsDes("ROWID"))
                 AbreTabela.SqlSELECT (SQL)
                 '****************************************************************************************************************
             Else
                 CartaoDes = PSqlRegSeq("CadCliente")
                 CartaoCli = CartaoDes
                 '****************************************************************************************************************
                 SQL = "UPDATE CadDestinatario SET " + Chr(13)
                 SQL = SQL + " Observacao = " + MSqlStr("SISTEMA COBRANÇA - CARTÃO NUM :" + CartaoDes)
                 SQL = SQL + " WHERE " + Chr(13)
                 SQL = SQL + " ROWID = " + MSqlStr(TblConsDes("ROWID"))
                 AbreTabela.SqlSELECT (SQL)
                 '****************************************************************************************************************
                 SQL = " INSERT INTO CadCliente(" + Chr(13)
                 SQL = SQL + " Cartao , " + Chr(13)
                 SQL = SQL + " CgcCpf , " + Chr(13)
                 SQL = SQL + " Cep , " + Chr(13)
                 SQL = SQL + " Nome , " + Chr(13)
                 SQL = SQL + " Endereco , " + Chr(13)
                 SQL = SQL + " Numero , " + Chr(13)
                 SQL = SQL + " Bairro, " + Chr(13)
                 SQL = SQL + " Fone , " + Chr(13)
                 SQL = SQL + " Loja , " + Chr(13)
                 SQL = SQL + " CartaoAtivo , " + Chr(13)
                 SQL = SQL + " Tipo , " + Chr(13)
                 SQL = SQL + " Observacao , " + Chr(13)
                 SQL = SQL + " Inclusao, " + Chr(13)
                 SQL = SQL + " UltimaAlteracao) " + Chr(13)
                 SQL = SQL + " VALUES( " + Chr(13)
                 SQL = SQL + MSqlStr(CartaoDes) + " ," + Chr(13)
                 SQL = SQL + MSqlStr(CnpjCpfDes) + " ," + Chr(13)
                 SQL = SQL + MSqlStr(TblConsDes("Cep")) + " ," + Chr(13)
                 SQL = SQL + MSqlStr(TblConsDes("Nome")) + " ," + Chr(13)
                 SQL = SQL + MSqlStr(MNull(TblConsDes("Endereco"))) + " ," + Chr(13)
                 SQL = SQL + MSqlStr(MNull(TblConsDes("Numero"))) + " ," + Chr(13)
                 SQL = SQL + MSqlStr(MNull(TblConsDes("Bairro"))) + " ," + Chr(13)
                 SQL = SQL + MSqlStr(MNull(TblConsDes("Fone1"))) + " ," + Chr(13)
                 SQL = SQL + MSqlStr(TblConsDes("Empresa")) + " ," + Chr(13)
                 SQL = SQL + MSqlStr("X") + " ," + Chr(13)
                 SQL = SQL + MSqlStr(TblConsDes("Condicao2")) + " ," + Chr(13)
                 SQL = SQL + MSqlStr("CLIENTE INCLUIDO PELO SISTEMA DE CARTEIRA - CODIGO : " + CodigoDes) + " ," + Chr(13)
                 SQL = SQL + MSqlDat(TblConsDes("Cadastro")) + " ," + Chr(13)
                 SQL = SQL + MSqlDat(Format(Date, "DD/MM/YYYY")) + " )"
                 AbreTabela.SqlSELECT (SQL)
                 '****************************************************************************************************************
                 CartaoOk = True
                 CnpjCpfCli = CnpjCpfDes
                 CartaoCli = CartaoDes
                 '****************************************************************************************************************
                 OkGeral = True
             End If
             Set TblConsCli = Nothing
         End If
         '************************************************************************************************************************
         If Okk = True Then
             '********************************************************************************************************************
             SQL = " DELETE CobDoc WHERE Especie = " + MSqlStr("CV") + " AND Cartao = " + MSqlStr(CartaoCli)
             AbreTabela.SqlSELECT (SQL)
             '********************************************************************************************************************
             SQL = " DELETE CobDoc WHERE Especie = " + MSqlStr("CV") + " AND CnpjCpf = " + MSqlStr(CnpjCpfCli)
             AbreTabela.SqlSELECT (SQL)
             '********************************************************************************************************************
             SQL = " SELECT COUNT(*) FROM CartDocumento WHERE Devedor = " + MSqlStr(CodigoDes)
             SQL = SQL + " AND Pagamento IS NULL"
             Set TblCons = AbreTabela.SqlSELECT(SQL)
             If TblCons(0) > 0 Then
                 Set TblCons = Nothing
                 '****************************************************************************************************************
                 SQL = " SELECT MAX(Registro) FROM CobDoc "
                 SQL = SQL + " WHERE Registro > = " + MSqlStr("00" + "00000000") + " AND Registro < = " + MSqlStr("00" + "99999999")
                 Set TblConsDoc = AbreTabela.SqlSELECT(SQL)
                 Registro = MVal(TblConsDoc(0))
                 Set TblConsDoc = Nothing
                 '****************************************************************************************************************
                 SQL = " SELECT * FROM CartDocumento WHERE Devedor = " + MSqlStr(CodigoDes)
                 SQL = SQL + " AND Pagamento IS NULL"
                 SQL = SQL + " AND Especie = " + MSqlStr("CV")
                 Set TblConsDoc = AbreTabela.SqlSELECT(SQL)
                 If Not (TblConsDoc.EOF) Then
                     TblConsDoc.MoveFirst
                     While Not (TblConsDoc.EOF)
                         SQL = " INSERT INTO CobDoc (" + Chr(13)
                         SQL = SQL + " Registro" + ", " + Chr(13)
                         SQL = SQL + " Entrada" + ", " + Chr(13)
                         SQL = SQL + " Lote" + ", " + Chr(13)
                         SQL = SQL + " Loja" + ", " + Chr(13)
                         SQL = SQL + " Checkout" + ", " + Chr(13)
                         SQL = SQL + " Documento" + ", " + Chr(13)
                         SQL = SQL + " Especie" + ", " + Chr(13)
                         SQL = SQL + " Banco" + ", " + Chr(13)
                         SQL = SQL + " Agencia" + ", " + Chr(13)
                         SQL = SQL + " Conta" + ", " + Chr(13)
                         SQL = SQL + " Nome" + ", " + Chr(13)
                         SQL = SQL + " Observacao" + ", " + Chr(13)
                         SQL = SQL + " Emissao" + ", " + Chr(13)
                         SQL = SQL + " Vencimento" + ", " + Chr(13)
                         SQL = SQL + " Pagamento" + ", " + Chr(13)
                         SQL = SQL + " Valor" + ", " + Chr(13)
                         SQL = SQL + " Cobrador" + ", " + Chr(13)
                         SQL = SQL + " Alinea" + ", " + Chr(13)
                         SQL = SQL + " Transmitido" + ", " + Chr(13)
                         SQL = SQL + " Efetivado" + ", " + Chr(13)
                         SQL = SQL + " Financeiro" + ", " + Chr(13)
                         SQL = SQL + " Alterado" + ", " + Chr(13)
                         SQL = SQL + " CnpjCpf" + ", " + Chr(13)
                         SQL = SQL + " Cartao" + ", " + Chr(13)
                         SQL = SQL + " CnpjCpfResponsavel" + "," + Chr(13)
                         SQL = SQL + " Responsavel" + ") " + Chr(13)
                         SQL = SQL + " VALUES( " + Chr(13)
                         Registro = Registro + 1
                         MascTip = "##########": MascCpo = Registro: Mascara
                         SQL = SQL + MSqlStr(MascRet) + ", " + Chr(13)                                                           'REGISTRO
                         SQL = SQL + MSqlDat(TblConsDoc("Emissao")) + ", " + Chr(13)                                             'ENTRADA
                         SQL = SQL + MSqlStr("00") + ", " + Chr(13)                                                              'LOTE
                         SQL = SQL + MSqlStr(EmpresaBase) + ", " + Chr(13)                                                       'LOJA
                         SQL = SQL + MSqlStr("00") + ", " + Chr(13)                                                              'CHECKOUT
                         SQL = SQL + MSqlStr(Replace(TblConsDoc("Documento"), "-", "")) + ", " + Chr(13)                         'Documento
                         SQL = SQL + MSqlStr("CV") + ", " + Chr(13)                                                              'ESPECIE
                         SQL = SQL + MSqlStr("000") + ", " + Chr(13)                                                             'BANCO
                         SQL = SQL + MSqlStr("0000000") + ", " + Chr(13)                                                         'AGENCIA
                         SQL = SQL + MSqlStr("000000000") + ", " + Chr(13)                                                       'CONTA
                         SQL = SQL + MSqlStr(Left(TblConsDes("Nome"), 30)) + ", " + Chr(13)                                      'NOME
                         SQL = SQL + MSqlStr(Left("INCLUIDO DO CARTEIRA EM " + Format(Date, "DD/MM/YYYY"), 30)) + ", " + Chr(13) 'OBSERVACAO
                         SQL = SQL + MSqlDat(TblConsDoc("Emissao")) + ", " + Chr(13)                                             'EMISSAO
                         SQL = SQL + MSqlDat(TblConsDoc("Vencimento")) + ", " + Chr(13)                                          'VENCIMENTO
                         SQL = SQL + " Null" + ", " + Chr(13)                                                                     'PAGAMENTO
                         SQL = SQL + MSqlNum(TblConsDoc("Valor")) + ", " + Chr(13)                                               'VALOR
                         SQL = SQL + MSqlStr("99") + ", " + Chr(13)                                                              'COBRADOR
                         SQL = SQL + MSqlStr("00") + ", " + Chr(13)                                                              'ALINEA
                         SQL = SQL + " Null" + ", " + Chr(13)                                                                     'TRANSMITIDO
                         SQL = SQL + " Null" + ", " + Chr(13)                                                                     'EFETIVADO
                         SQL = SQL + " Null" + ", " + Chr(13)                                                                     'FINANCEIRO
                         MascTip = "##/##/####": MascCpo = Format(Date, "DDMMYY"): Mascara
                         SQL = SQL + MascRetSql + ", " + Chr(13)                                                                 'ALTERADO
                         SQL = SQL + MSqlStr(CnpjCpfDes) + ", " + Chr(13)                                                        'CNPJCPFCHEQUE
                         SQL = SQL + MSqlStr(CartaoCli) + " ," + Chr(13)                                                         'CARTAO
                         SQL = SQL + MSqlStr(CnpjCpfDes) + ", " + Chr(13)                                                        'CNPJCPFRESPONSAVEL
                         SQL = SQL + MSqlStr(CartaoCli) + ") " + Chr(13)                                                         'CARTAORESPONSAVEL
                         AbreTabela.SqlSELECT (SQL)
                         TblConsDoc.MoveNext
                     Wend
                 End If
             End If
         End If
     End If
     Screen.MousePointer = 0
End Sub
'*********************************************************************************************************************************
'************************************************** ENTREGA **********************************************************************
'*********************************************************************************************************************************
Private Sub CmdEntrega_GotFocus(Index As Integer)
    ScrollEntrega.Value = 0
    FraEntregaNavega.Left = 0
End Sub
Private Sub CmdEntrega_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub CmdEntrega_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        FraEndEntrega.Visible = False
        TxtCepEntr.SetFocus
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdEntrega(Index).SetFocus
End Sub
Private Sub CmdEntrega_Click(Index As Integer)
    If TxtCodigo = "" Then Exit Sub
    If Index = 0 And Not (Opcao = "I" Or Opcao = "A") Then
        FraEndEntrega.Visible = False
        Exit Sub
    End If
    If TxtGridEntrega(1) = "" Then GoTo 1000
    If ColunaEntregaSel = "" Then ColunaEntregaSel = "Sequencia"
    If Index = 2 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " CadDestinatarioEntregaTmp.Sequencia AS " + DBGridEntrega.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CadDestinatarioEntregaTmp.Cepentr AS " + DBGridEntrega.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " TRIM(Cep.Nome)||'-'||Cep.Uf AS " + DBGridEntrega.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " CadDestinatarioEntregaTmp.Enderecoentr AS " + DBGridEntrega.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " CadDestinatarioEntregaTmp.Numeroentr AS " + DBGridEntrega.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " CadDestinatarioEntregaTmp.Bairroentr AS " + DBGridEntrega.Columns(5).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " CadDestinatarioEntregaTmp" + " ," + Chr(13)
        SQL = SQL + " Cep"
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " CadDestinatarioEntregaTmp.CepEntr = Cep.Codigo " + Chr(13)
        '************************************************************************************************************************
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaEntregaSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaEntregaSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",CadDestinatarioEntregaTmp.Sequencia"
        Else
            SQL = SQL + " ORDER BY CadDestinatarioEntregaTmp.Sequencia"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridCadDestinatarioEntrega.Close
        On Error GoTo 0
        TblGridCadDestinatarioEntrega.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridEntrega.DataSource = TblGridCadDestinatarioEntrega
        If Not (TblGridCadDestinatarioEntrega.EOF) Then TblGridCadDestinatarioEntrega.MoveFirst
        '************************************************************************************************************************
        CmdEntregaDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridEntrega(0) = "" Then
        TxtGridEntrega(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para AS Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtGridEntrega(0) = "" Then TxtGridEntrega(0).SetFocus: Exit Sub
    If TxtGridEntrega(1) = "" Then TxtGridEntrega(1).SetFocus: Exit Sub
    If TxtGridEntrega(2) = "" Then TxtGridEntrega(2).SetFocus: Exit Sub
    If TxtGridEntrega(3) = "" Then TxtGridEntrega(3).SetFocus: Exit Sub
  ' If TxtGridEntrega(4) = "" Then TxtGridEntrega(4).SetFocus: Exit Sub
    If TxtGridEntrega(5) = "" Then TxtGridEntrega(5).SetFocus: Exit Sub
    '********************************************* GRAVAR ***********************************************************************
    SQL = " DELETE CadDestinatarioEntregaTmp " + Chr(13)
    SQL = SQL + " WHERE Sequencia = " + MSqlStr(TxtGridEntrega(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Or Index = 3 Then
        SQL = " INSERT INTO CadDestinatarioEntregaTmp (" + Chr(13)
        SQL = SQL + " Codigo" + ", " + Chr(13)
        SQL = SQL + " Sequencia" + ", " + Chr(13)
        SQL = SQL + " Cepentr" + ", " + Chr(13)
        SQL = SQL + " Enderecoentr" + ", " + Chr(13)
        SQL = SQL + " Numeroentr" + ", " + Chr(13)
        SQL = SQL + " Bairroentr" + ") " + Chr(13)
        SQL = SQL + " VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridEntrega(0)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridEntrega(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridEntrega(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridEntrega(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridEntrega(5)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        If Opcao <> "I" Then
            '********************************************* ENTREGA ******************************************************************
            SQL = " DELETE FROM CadDestinatarioEntrega WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
            SQL = SQL + " AND Sequencia = " + MSqlStr(TxtGridEntrega(0))
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " INSERT INTO CadDestinatarioEntrega " + Chr(13)
            SQL = SQL + " SELECT * FROM CadDestinatarioEntregaTmp WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
            SQL = SQL + " AND Sequencia = " + MSqlStr(TxtGridEntrega(0))
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
        End If
    End If
    '****************************************************************************************************************************
    If Index = 3 Then
        TxtCepEntr = TxtGridEntrega(1)
        TxtEnderecoEntr = TxtGridEntrega(3)
        TxtNumeroEntr = TxtGridEntrega(4)
        TxtBairroEntr = TxtGridEntrega(5)
        LblEndEntrega = "ULT.END.ENTREGA:" + TxtEnderecoEntr + " " + MNull(TxtNumeroEntr) + " " + TxtBairroEntr + TxtCepEntr + "-" + LblCepEntrDescricao
        '****************************************************************************************************************************
        SQL = " SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCepEntr)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            LblCepEntrDescricao.Caption = Trim(TblCons("Nome")) + "/" + TblCons("Uf")
            If Not IsNull(TblCons("Endereco")) And TxtEndereco = "" Then TxtEndereco = TblCons("Endereco")
            If Not IsNull(TblCons("Bairro")) And TxtBairro = "" Then TxtBairro = TblCons("Bairro")
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
        For A = 0 To 5
            TxtGridEntrega(A) = ""
        Next A
        FraEndEntrega.Visible = False
        TxtCepEntr.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    DisplayEntrega
    '****************************************************************************************************************************
1000
    For A = 0 To 5
        TxtGridEntrega(A) = ""
    Next A
    TxtGridEntrega(0).SetFocus
End Sub
Private Sub DisplayEntrega()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " CadDestinatarioEntregaTmp.Sequencia AS " + DBGridEntrega.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadDestinatarioEntregaTmp.Cepentr AS " + DBGridEntrega.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " TRIM(Cep.Nome)||'-'||Cep.Uf AS " + DBGridEntrega.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CadDestinatarioEntregaTmp.Enderecoentr AS " + DBGridEntrega.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " CadDestinatarioEntregaTmp.Numeroentr AS " + DBGridEntrega.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " CadDestinatarioEntregaTmp.Bairroentr AS " + DBGridEntrega.Columns(5).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " CadDestinatarioEntregaTmp" + " ," + Chr(13)
    SQL = SQL + " Cep"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " CadDestinatarioEntregaTmp.CepEntr = Cep.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY CadDestinatarioEntregaTmp.Sequencia"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadDestinatarioEntrega.Close
    On Error GoTo 0
    TblGridCadDestinatarioEntrega.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridEntrega.DataSource = TblGridCadDestinatarioEntrega
    If Not (TblGridCadDestinatarioEntrega.EOF) Then TblGridCadDestinatarioEntrega.MoveLast
    '****************************************************************************************************************************
    CmdEntregaScroll.Min = 1
    If TblGridCadDestinatarioEntrega.RecordCount > 2 Then
        CmdEntregaScroll.Max = TblGridCadDestinatarioEntrega.RecordCount
    Else
        CmdEntregaScroll.Max = 2
    End If
    CmdEntregaScroll.Value = CmdEntregaScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdEntregaFirst_Click()
    On Error Resume Next
    If Not (TblGridCadDestinatarioEntrega.EOF) Then TblGridCadDestinatarioEntrega.MoveFirst
    CmdEntregaFirst.SetFocus
    '****************************************************************************************************************************
    CmdEntregaScroll.Min = 1
    CmdEntregaScroll.Value = 1
    CmdEntregaDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdEntregaPrevious_Click()
    On Error Resume Next
    If Not TblGridCadDestinatarioEntrega.BOF Then TblGridCadDestinatarioEntrega.MovePrevious
    If DBGridEntrega.Row < 0 Then TblGridCadDestinatarioEntrega.MoveFirst
    CmdEntregaPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdEntregaScroll.Value > CmdEntregaScroll.Min Then CmdEntregaScroll.Value = CmdEntregaScroll.Value - 1
    CmdEntregaDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdEntregaNext_Click()
    On Error Resume Next
    If Not TblGridCadDestinatarioEntrega.EOF Then TblGridCadDestinatarioEntrega.MoveNext
    If DBGridEntrega.Row < 0 Then TblGridCadDestinatarioEntrega.MoveLast
    CmdEntregaNext.SetFocus
    '****************************************************************************************************************************
    If CmdEntregaScroll.Value > CmdEntregaScroll.Min Then CmdEntregaScroll.Value = CmdEntregaScroll.Value + 1
    CmdEntregaDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdEntregaLast_Click()
    On Error Resume Next
    If Not (TblGridCadDestinatarioEntrega.EOF) Then TblGridCadDestinatarioEntrega.MoveLast
    CmdEntregaLast.SetFocus
    '****************************************************************************************************************************
    CmdEntregaScroll.Min = 1
    CmdEntregaScroll.Value = CmdEntregaScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdEntregaScroll_Scroll()
    On Error Resume Next
    If Not (TblGridCadDestinatarioEntrega.EOF) Then TblGridCadDestinatarioEntrega.MoveFirst
    For A = 1 To CmdEntregaScroll.Value - 1
        If Not TblGridCadDestinatarioEntrega.EOF Then TblGridCadDestinatarioEntrega.MoveNext
    Next A
    If DBGridEntrega.Row < 0 Then TblGridCadDestinatarioEntrega.MoveLast
    CmdEntregaDisp
End Sub
Private Sub CmdEntregaDisp()
    On Error Resume Next
    ColunaEntregaSel = DBGridEntrega.Columns(DBGridEntrega.SelStartCol).DataField
    CmdEntrega(2).ToolTipText = "Classificar por " + ColunaEntregaSel
    On Error Resume Next
    For A = 0 To 5
        TxtGridEntrega(A) = DBGridEntrega.Columns(A)
    Next A
End Sub
Private Sub DBGridEntrega_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaEntregaSel = DBGridEntrega.Columns(DBGridEntrega.SelStartCol).DataField
    CmdEntrega(2).ToolTipText = "Classificar por " + ColunaEntregaSel
    On Error Resume Next
    For A = 0 To 5
        TxtGridEntrega(A) = DBGridEntrega.Columns(A)
    Next A
    TxtCepEntr = TxtGridEntrega(1)
    TxtEnderecoEntr = TxtGridEntrega(3)
    TxtNumeroEntr = TxtGridEntrega(4)
    TxtBairroEntr = TxtGridEntrega(5)
    LblEndEntrega = "ULT.END.ENTREGA:" + TxtEnderecoEntr + " " + MNull(TxtNumeroEntr) + " " + TxtBairroEntr + TxtCepEntr + "-" + LblCepEntrDescricao
    TxtGridEntrega(0).SetFocus
End Sub
Private Sub TxtGridEntrega_GotFocus(Index As Integer)
    If Index = 0 Then
        TxtGridEntrega(0).ToolTipText = "Sequencial automático - Branquear para sair"
        If (TxtGridEntrega(Index) = "" Or Val(TxtGridEntrega(Index)) = 0) Then
            SQL = " SELECT Max(Sequencia) FROM CadDestinatarioEntregaTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons(0)) Then
                Sequencial = 1
            Else
                Sequencial = MNull(TblCons(0)) + 1
            End If
            Set TblCons = Nothing
            '***************************************************************************************************************************
            TxtGridEntrega(Index) = MFormat(Sequencial, "###")
        End If
    End If
    '****************************************************************************************************************************
    If Index = 1 Then
        MensStatusBar "[F1]-Grid"
    End If
    '****************************************************************************************************************************
    TxtGridEntrega(Index).SelStart = 0
    TxtGridEntrega(Index).SelLength = Len(TxtGridEntrega(Index))
    TxtGridEntrega(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridEntrega(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollEntrega.Value = ScrollPosicao
    FraEntregaNavega.Left = -ScrollEntrega.Value
End Sub
Private Sub TxtGridEntrega_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = 27 Then
        FraEndEntrega.Visible = False
        TxtEMail.SetFocus
        Exit Sub
    End If
    If Index = 1 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridEntrega(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridEntrega(Index)
            FrmGridCepPadrao.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridEntrega_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 1 Then TxtGridEntrega(3).SetFocus: Exit Sub
        If Index = 0 And TxtGridEntrega(0) = "" Then
            FraEndEntrega.Visible = False
            TxtCepEntr.SetFocus
            Exit Sub
        End If
        If Index = 5 Then
            CmdEntrega(0).SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridEntrega_LostFocus(Index As Integer)
    Dim Masc(5) As String
    Masc(0) = "###"                     'Sequencia
    Masc(1) = "########"                'Cepentr
    Masc(2) = ""                        'Nome
    Masc(3) = ""                        'Enderecoentr
    Masc(4) = ""                        'Numeroentr
    Masc(5) = ""                        'Bairroentr
    TxtGridEntrega(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridEntrega(0) = "" And FocoPoint = False Then
        For A = 0 To 5
            TxtGridEntrega(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridEntrega(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridEntrega(Index): Mascara: TxtGridEntrega(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " CadDestinatarioEntregaTmp.Sequencia AS " + DBGridEntrega.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadDestinatarioEntregaTmp.Cepentr AS " + DBGridEntrega.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " TRIM(Cep.Nome)||'-'||Cep.Uf AS " + DBGridEntrega.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " CadDestinatarioEntregaTmp.Enderecoentr AS " + DBGridEntrega.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " CadDestinatarioEntregaTmp.Numeroentr AS " + DBGridEntrega.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " CadDestinatarioEntregaTmp.Bairroentr AS " + DBGridEntrega.Columns(5).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " CadDestinatarioEntregaTmp" + " ," + Chr(13)
            SQL = SQL + " Cep"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " CadDestinatarioEntregaTmp.CepEntr = Cep.Codigo " + Chr(13)
            SQL = SQL + " AND  CadDestinatarioEntregaTmp.Sequencia = " + MSqlStr(TxtGridEntrega(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 5
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridEntrega(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridEntrega(A): Mascara: TxtGridEntrega(A) = MascRet
                        End If
                    Else
                        TxtGridEntrega(A) = ""
                    End If
                Next A
            Else
                Set TblCons = Nothing
            End If
            Set TblCons = Nothing
        End If
        If Index = 1 Then
            CepPadrao = TxtGridEntrega(1): VerCepPadrao
            SQL = " SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtGridEntrega(1))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                  MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
                  TxtGridEntrega(Index).SetFocus
                  Set TblCons = Nothing
                  Exit Sub
             Else
                TxtGridEntrega(Index + 1) = TblCons("Nome") + " " + TblCons("Uf")
                If Not IsNull(TblCons("Endereco")) And TxtGridEntrega(Index + 2) = "" Then TxtGridEntrega(Index + 2) = TblCons("Endereco")
                If Not IsNull(TblCons("Bairro")) And TxtGridEntrega(Index + 4) = "" Then TxtGridEntrega(Index + 4) = TblCons("Bairro")
                Set TblCons = Nothing
             End If
        End If
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ControlFormOk = False
    ServerOk = ""
    Screen.MousePointer = 0
End Sub


