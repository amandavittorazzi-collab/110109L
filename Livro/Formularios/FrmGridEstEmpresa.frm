VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form FrmGridEstEmpresa 
   AutoRedraw      =   -1  'True
   Caption         =   "Consulta de Estoques por Empresas"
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
   Icon            =   "FrmGridEstEmpresa.frx":0000
   LinkTopic       =   "Form7"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FraAnalise 
      BorderStyle     =   0  'None
      Height          =   2700
      Left            =   8760
      TabIndex        =   0
      Top             =   720
      Width           =   11475
      Begin VB.Image ImgAnalise 
         BorderStyle     =   1  'Fixed Single
         Height          =   1400
         Left            =   5010
         Picture         =   "FrmGridEstEmpresa.frx":08CA
         Stretch         =   -1  'True
         Top             =   500
         Width           =   1425
      End
      Begin VB.Image Image2 
         BorderStyle     =   1  'Fixed Single
         Height          =   1900
         Left            =   8010
         Picture         =   "FrmGridEstEmpresa.frx":188D
         Stretch         =   -1  'True
         Top             =   200
         Width           =   2250
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1900
         Left            =   1440
         Picture         =   "FrmGridEstEmpresa.frx":B25D
         Stretch         =   -1  'True
         Top             =   200
         Width           =   2250
      End
      Begin VB.Label LblAnalise 
         AutoSize        =   -1  'True
         Caption         =   "Analisando ..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   480
         Left            =   4590
         TabIndex        =   1
         Top             =   1600
         Width           =   2610
      End
   End
   Begin VB.Frame FraBase 
      Caption         =   "FraBase"
      Height          =   2650
      Left            =   0
      TabIndex        =   15
      Top             =   2800
      Width           =   11500
      Begin VB.Frame FraJanela 
         Caption         =   "FraJanela"
         Height          =   2000
         Left            =   1000
         TabIndex        =   28
         Top             =   300
         Width           =   10500
         Begin VB.Frame FraNavega 
            Caption         =   "FraNavega"
            Height          =   2000
            Left            =   0
            TabIndex        =   29
            Top             =   0
            Width           =   20100
            Begin VB.Label LblDesc3 
               BackColor       =   &H00FF0000&
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   195
               Index           =   1
               Left            =   0
               TabIndex        =   38
               Top             =   0
               Width           =   19995
            End
            Begin VB.Label LblEstoque 
               BackColor       =   &H00FFC0FF&
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Index           =   1
               Left            =   0
               TabIndex        =   37
               Top             =   210
               Width           =   19995
            End
            Begin VB.Label LblDemanda 
               BackColor       =   &H00FFC0C0&
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Index           =   1
               Left            =   0
               TabIndex        =   36
               Top             =   420
               Width           =   19995
            End
            Begin VB.Label LblDisponivel 
               BackColor       =   &H00FFFFC0&
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Index           =   1
               Left            =   0
               TabIndex        =   35
               Top             =   645
               Width           =   19995
            End
            Begin VB.Label LblVenda 
               BackColor       =   &H00E0E0E0&
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Index           =   1
               Left            =   0
               TabIndex        =   34
               Top             =   1530
               Width           =   19995
            End
            Begin VB.Label LblCompra 
               BackColor       =   &H00C0FFC0&
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Index           =   1
               Left            =   0
               TabIndex        =   33
               Top             =   870
               Width           =   19995
            End
            Begin VB.Label LblDevolucao 
               BackColor       =   &H00FFFFFF&
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Index           =   1
               Left            =   0
               TabIndex        =   32
               Top             =   1740
               Width           =   19995
            End
            Begin VB.Label LblUltPedido 
               BackColor       =   &H00C0FFFF&
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Index           =   1
               Left            =   0
               TabIndex        =   31
               Top             =   1080
               Width           =   19995
            End
            Begin VB.Label LblAndamento 
               BackColor       =   &H00C0E0FF&
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Index           =   1
               Left            =   0
               TabIndex        =   30
               Top             =   1305
               Width           =   19995
            End
         End
      End
      Begin VB.HScrollBar Scroll 
         Height          =   255
         LargeChange     =   1100
         Left            =   390
         Max             =   6010
         Min             =   60
         SmallChange     =   600
         TabIndex        =   16
         Top             =   2370
         Value           =   100
         Width           =   11115
      End
      Begin VB.Label LblDesc3 
         BackColor       =   &H00FF0000&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   0
         Left            =   30
         TabIndex        =   27
         Top             =   300
         Width           =   920
      End
      Begin VB.Label LblEstoque 
         BackColor       =   &H00FFC0FF&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   0
         Left            =   30
         TabIndex        =   26
         Top             =   510
         Width           =   920
      End
      Begin VB.Label LblDemanda 
         BackColor       =   &H00FFC0C0&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   0
         Left            =   30
         TabIndex        =   25
         Top             =   720
         Width           =   920
      End
      Begin VB.Label LblDisponivel 
         BackColor       =   &H00FFFFC0&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   0
         Left            =   30
         TabIndex        =   24
         Top             =   945
         Width           =   920
      End
      Begin VB.Label LblVenda 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   0
         Left            =   30
         TabIndex        =   23
         Top             =   1830
         Width           =   920
      End
      Begin VB.Label LblCompra 
         BackColor       =   &H00C0FFC0&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   0
         Left            =   30
         TabIndex        =   22
         Top             =   1170
         Width           =   920
      End
      Begin VB.Label LblDevolucao 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   0
         Left            =   30
         TabIndex        =   21
         Top             =   2040
         Width           =   920
      End
      Begin VB.Label LblUltPedido 
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   0
         Left            =   30
         TabIndex        =   20
         Top             =   1380
         Width           =   920
      End
      Begin VB.Label LblAndamento 
         BackColor       =   &H00C0E0FF&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   0
         Left            =   30
         TabIndex        =   19
         Top             =   1605
         Width           =   920
      End
      Begin VB.Label LblDesc2 
         Alignment       =   2  'Center
         BackColor       =   &H0000FF00&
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
         Height          =   255
         Left            =   5385
         TabIndex        =   18
         Top             =   0
         Width           =   6000
      End
      Begin VB.Label LblDesc1 
         Alignment       =   2  'Center
         BackColor       =   &H0000FFFF&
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
         Height          =   255
         Left            =   60
         TabIndex        =   17
         Top             =   0
         Width           =   5325
      End
   End
   Begin VB.Frame FraPrincipal 
      BorderStyle     =   0  'None
      Height          =   6345
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   11565
      Begin Threed.SSCommand CmdReSize 
         Height          =   255
         Left            =   30
         TabIndex        =   39
         Tag             =   "NoResize"
         ToolTipText     =   "Formulário com Tecnologia Linner ReSizer"
         Top             =   150
         Width           =   255
         _Version        =   65536
         _ExtentX        =   441
         _ExtentY        =   441
         _StockProps     =   78
         BevelWidth      =   1
         Picture         =   "FrmGridEstEmpresa.frx":13CCB
      End
      Begin VB.TextBox TxtInicial 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   360
         Left            =   1580
         TabIndex        =   10
         Top             =   5925
         Width           =   3870
      End
      Begin VB.TextBox TxtFinal 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   360
         Left            =   5640
         TabIndex        =   8
         Top             =   5925
         Width           =   4155
      End
      Begin VB.TextBox LblParte 
         Alignment       =   2  'Center
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   5640
         TabIndex        =   7
         Text            =   "Parte:"
         Top             =   5565
         Width           =   690
      End
      Begin VB.TextBox LblOpcao 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1580
         TabIndex        =   6
         Text            =   "Codigo :"
         Top             =   5580
         Width           =   3915
      End
      Begin VB.TextBox TxtParte 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   360
         Left            =   6405
         TabIndex        =   5
         Top             =   5565
         Width           =   3390
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   5460
         TabIndex        =   4
         Text            =   "a"
         Top             =   5925
         Width           =   210
      End
      Begin Threed.SSCommand CmdSair 
         Height          =   825
         Left            =   10550
         TabIndex        =   3
         ToolTipText     =   "FECHAR E SAIR"
         Top             =   5500
         Width           =   915
         _Version        =   65536
         _ExtentX        =   1605
         _ExtentY        =   1446
         _StockProps     =   78
         Caption         =   "Sair"
         BevelWidth      =   1
         Picture         =   "FrmGridEstEmpresa.frx":145A5
      End
      Begin MSDataGridLib.DataGrid DBGrid1 
         Bindings        =   "FrmGridEstEmpresa.frx":148BF
         Height          =   2655
         Left            =   0
         TabIndex        =   9
         Top             =   120
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   4683
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   -1  'True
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
         ColumnCount     =   60
         BeginProperty Column00 
            DataField       =   "Produto"
            Caption         =   "Produto"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "dd/MM/yy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "Ativo"
            Caption         =   "Ativo"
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
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "Capacidade"
            Caption         =   "Referencia"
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
            DataField       =   "Ean13"
            Caption         =   "Ean 13"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "d/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "Grupo"
            Caption         =   "Grupo"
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
            DataField       =   "GrupoNome"
            Caption         =   "Grupo Nome"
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
            DataField       =   "Classe"
            Caption         =   "Classe"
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
            DataField       =   "ClasseNome"
            Caption         =   "Classe Nome"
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
            DataField       =   "Total"
            Caption         =   "Total"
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
         BeginProperty Column10 
            DataField       =   "Empresa01"
            Caption         =   "Emp 01"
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
         BeginProperty Column11 
            DataField       =   "Empresa02"
            Caption         =   "Emp 02"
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
         BeginProperty Column12 
            DataField       =   "Empresa03"
            Caption         =   "Emp 03"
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
         BeginProperty Column13 
            DataField       =   "Empresa04"
            Caption         =   "Emp 04"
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
         BeginProperty Column14 
            DataField       =   "Empresa05"
            Caption         =   "Emp 05"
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
         BeginProperty Column15 
            DataField       =   "Empresa06"
            Caption         =   "Emp 06"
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
         BeginProperty Column16 
            DataField       =   "Empresa07"
            Caption         =   "Emp 07"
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
         BeginProperty Column17 
            DataField       =   "Empresa08"
            Caption         =   "Emp 08"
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
         BeginProperty Column18 
            DataField       =   "Empresa09"
            Caption         =   "Emp 09"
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
         BeginProperty Column19 
            DataField       =   "Empresa10"
            Caption         =   "Emp 10"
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
         BeginProperty Column20 
            DataField       =   "Empresa11"
            Caption         =   "Emp 11"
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
         BeginProperty Column21 
            DataField       =   "Empresa12"
            Caption         =   "Emp 12"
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
         BeginProperty Column22 
            DataField       =   "Empresa13"
            Caption         =   "Emp 13"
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
         BeginProperty Column23 
            DataField       =   "Empresa14"
            Caption         =   "Emp 14"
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
         BeginProperty Column24 
            DataField       =   "Empresa15"
            Caption         =   "Emp 15"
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
         BeginProperty Column25 
            DataField       =   "Empresa16"
            Caption         =   "Emp 16"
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
         BeginProperty Column26 
            DataField       =   "Empresa17"
            Caption         =   "Emp 17"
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
         BeginProperty Column27 
            DataField       =   "Empresa18"
            Caption         =   "Emp 18"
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
         BeginProperty Column28 
            DataField       =   "Empresa19"
            Caption         =   "Emp 19"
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
         BeginProperty Column29 
            DataField       =   "Empresa20"
            Caption         =   "Emp 20"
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
         BeginProperty Column30 
            DataField       =   "Empresa21"
            Caption         =   "Empr 21"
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
         BeginProperty Column31 
            DataField       =   "Empresa22"
            Caption         =   "Emp 22"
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
         BeginProperty Column32 
            DataField       =   "Empresa23"
            Caption         =   "Emp 23"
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
         BeginProperty Column33 
            DataField       =   "Empresa24"
            Caption         =   "Empr 24"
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
         BeginProperty Column34 
            DataField       =   "Empresa25"
            Caption         =   "Emp 25"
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
         BeginProperty Column35 
            DataField       =   "Empresa26"
            Caption         =   "Emp 26"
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
         BeginProperty Column36 
            DataField       =   "Empresa27"
            Caption         =   "Emp 27"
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
         BeginProperty Column37 
            DataField       =   "Empresa28"
            Caption         =   "Emp 28"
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
         BeginProperty Column38 
            DataField       =   "Empresa29"
            Caption         =   "Emp 29"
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
         BeginProperty Column39 
            DataField       =   "Empresa30"
            Caption         =   "Emp 30"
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
         BeginProperty Column40 
            DataField       =   "Empresa31"
            Caption         =   "Emp 31"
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
         BeginProperty Column41 
            DataField       =   "Empresa32"
            Caption         =   "Emp 32"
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
         BeginProperty Column42 
            DataField       =   "Empresa33"
            Caption         =   "Emp 33"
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
         BeginProperty Column43 
            DataField       =   "Empresa34"
            Caption         =   "Emp 34"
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
         BeginProperty Column44 
            DataField       =   "Empresa35"
            Caption         =   "Emp 35"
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
         BeginProperty Column45 
            DataField       =   "Empresa36"
            Caption         =   "Emp 36"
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
         BeginProperty Column46 
            DataField       =   "Empresa37"
            Caption         =   "Emp 37"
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
         BeginProperty Column47 
            DataField       =   "Empresa38"
            Caption         =   "Emp 38"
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
         BeginProperty Column48 
            DataField       =   "Empresa39"
            Caption         =   "Emp 39"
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
         BeginProperty Column49 
            DataField       =   "Empresa40"
            Caption         =   "Emp 40"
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
         BeginProperty Column50 
            DataField       =   "Empresa41"
            Caption         =   "Emp 41"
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
         BeginProperty Column51 
            DataField       =   "Empresa42"
            Caption         =   "Emp 42"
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
         BeginProperty Column52 
            DataField       =   "Empresa43"
            Caption         =   "Emp 43"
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
         BeginProperty Column53 
            DataField       =   "Empresa44"
            Caption         =   "Emp 44"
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
         BeginProperty Column54 
            DataField       =   "Empresa45"
            Caption         =   "Emp 45"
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
         BeginProperty Column55 
            DataField       =   "Empresa46"
            Caption         =   "Emp 46"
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
         BeginProperty Column56 
            DataField       =   "Empresa47"
            Caption         =   "Emp 47"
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
         BeginProperty Column57 
            DataField       =   "Empresa48"
            Caption         =   "Emp 48"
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
         BeginProperty Column58 
            DataField       =   "Empresa49"
            Caption         =   "Emp 49"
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
         BeginProperty Column59 
            DataField       =   "Empresa50"
            Caption         =   "Trocas"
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
            BeginProperty Column00 
               Alignment       =   2
               ColumnWidth     =   720
            EndProperty
            BeginProperty Column01 
               Alignment       =   2
               ColumnWidth     =   480,189
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   989,858
            EndProperty
            BeginProperty Column03 
               Alignment       =   2
               ColumnWidth     =   929,764
            EndProperty
            BeginProperty Column04 
               Alignment       =   2
               ColumnWidth     =   1305,071
            EndProperty
            BeginProperty Column05 
               Alignment       =   2
               ColumnWidth     =   599,811
            EndProperty
            BeginProperty Column06 
            EndProperty
            BeginProperty Column07 
               Alignment       =   2
               ColumnWidth     =   569,764
            EndProperty
            BeginProperty Column08 
               ColumnWidth     =   3105,071
            EndProperty
            BeginProperty Column09 
               Alignment       =   1
               ColumnWidth     =   794,835
            EndProperty
            BeginProperty Column10 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column11 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column12 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column13 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column14 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column15 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column16 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column17 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column18 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column19 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column20 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column21 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column22 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column23 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column24 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column25 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column26 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column27 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column28 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column29 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column30 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column31 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column32 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column33 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column34 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column35 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column36 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column37 
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column38 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column39 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column40 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column41 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column42 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column43 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column44 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column45 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column46 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column47 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column48 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column49 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column50 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column51 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column52 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column53 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column54 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column55 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column56 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column57 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column58 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column59 
               Alignment       =   1
               ColumnWidth     =   645,165
            EndProperty
         EndProperty
      End
      Begin MSAdodcLib.Adodc Data1 
         Height          =   840
         Left            =   950
         Top             =   5500
         Width           =   9615
         _ExtentX        =   16960
         _ExtentY        =   1482
         ConnectMode     =   0
         CursorLocation  =   2
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   1
         CursorOptions   =   0
         CacheSize       =   50
         MaxRecords      =   0
         BOFAction       =   0
         EOFAction       =   0
         ConnectStringType=   1
         Appearance      =   1
         BackColor       =   -2147483633
         ForeColor       =   -2147483640
         Orientation     =   0
         Enabled         =   -1
         Connect         =   ""
         OLEDBString     =   ""
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   ""
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin Threed.SSCommand CmdFiltrar 
         Height          =   825
         Left            =   0
         TabIndex        =   11
         ToolTipText     =   "SELECIONAR"
         Top             =   5500
         Width           =   915
         _Version        =   65536
         _ExtentX        =   1605
         _ExtentY        =   1446
         _StockProps     =   78
         Caption         =   "Filtrar"
         BevelWidth      =   1
         Picture         =   "FrmGridEstEmpresa.frx":148D3
      End
      Begin Threed.SSCommand CmdOrdemDes 
         Height          =   555
         Left            =   450
         TabIndex        =   12
         ToolTipText     =   "DECRESCENTE"
         Top             =   5505
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   979
         _StockProps     =   78
         BevelWidth      =   1
         Picture         =   "FrmGridEstEmpresa.frx":14E6D
      End
      Begin Threed.SSCommand CmdOrdem 
         Height          =   555
         Left            =   0
         TabIndex        =   14
         ToolTipText     =   "CRESCENTE"
         Top             =   5500
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   979
         _StockProps     =   78
         BevelWidth      =   1
         Picture         =   "FrmGridEstEmpresa.frx":15407
      End
      Begin VB.Label LblOrdem 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Ordenar"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   300
         Left            =   0
         TabIndex        =   13
         Top             =   6045
         Width           =   915
      End
   End
End
Attribute VB_Name = "FrmGridEstEmpresa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim AA As Integer
'*********************************************************************************************************************************
Dim CpoDes(99) As String
Dim CpoMas(99) As String
Dim CpoPdr(99) As String
Dim CpoTab(99) As String
'*********************************************************************************************************************************
Dim SelCpo As String
Dim SelCol As String
Dim SelMas As String
'*********************************************************************************************************************************
Dim SqlBase As String
Dim SqlFrom As String
Dim SqlJoin As String
Dim SqlSelecionado As String
Dim SqlWhere As String
'*********************************************************************************************************************************
Dim TblCadProdutoEstoqueItem As Recordset
'*********************************************************************************************************************************

Dim Inicial  As String
Dim Final As String
Dim Parte  As String
'*********************************************************************************************************************************
Dim Empr(50) As Boolean

Private Sub Form_Load()
    ServerOk = "OK"
    Data1.ConnectionString = "Provider=OraOLEDB.Oracle.1;Password=" + SenhaOracle + ";Persist Security Info=True;User ID=" + UsuarioOracle + ";Data Source=" + ServicoOracle
    Data1.CursorLocation = adUseServer
    Tabela
    LblOpcao = "Produto"
    CmdFiltrar.Visible = True
    CmdOrdem.Visible = False
    CmdOrdemDes.Visible = False
    LblOrdem.Visible = False
    TxtParte = ""
    LblParte.Visible = False
    TxtParte.Visible = False
    FraAnalise.Left = 0
    FraAnalise.Top = 2800
    LblAnalise.Visible = False
    ImgAnalise.Top = 480
    '*****************************************************
    FraBase.BorderStyle = 0
    FraBase.Top = FraAnalise.Top
    FraBase.Left = 0
    FraBase.Height = 2650
    FraBase.Width = 11500
    '*****************************************************
    FraJanela.BorderStyle = 0
    FraJanela.Top = 300
    FraJanela.Left = 1000
    FraJanela.Height = 2000
    FraJanela.Width = 10500
    '*****************************************************
    FraNavega.BorderStyle = 0
    FraNavega.Top = 0
    FraNavega.Left = 0
    FraNavega.Height = 2000
    FraNavega.Width = 20100
    '*****************************************************
    Scroll.Left = 50
    Scroll.Top = FraNavega.Height + 300
    Scroll.Min = 0
    Scroll.Max = FraNavega.Width - FraJanela.Width + 100
    '*****************************************************
    ReSizePosition Me
    Me.Show
    DoEvents
    '*****************************************************
    For A = 1 To 50
        DBGrid1.Columns(A + 9).Visible = False
    Next A
    '*****************************************************
    SQL = "SELECT Codigo " + Chr(13)
    SQL = SQL + " FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo <= " + MSqlStr("50") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
           Empr(TblCons("Codigo")) = True
           DBGrid1.Columns(TblCons("Codigo") + 9).Visible = True
           TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    DispGrid
    TxtInicial.SelStart = 0
    TxtInicial.SelLength = Len(TxtInicial)
End Sub
Private Sub Scroll_Change()
    FraNavega.Left = -Scroll.Value
End Sub
Private Sub CmdReSize_Click()
        Me.Width = Me.Width * 1.1
        Me.Height = Me.Height * 1.1
        Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
End Sub
Private Sub Form_Resize()
    If ReSizeTest(Me) = False Then Exit Sub
    ReSizeControl Me
    ReSizeForm Me
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
    ReSizeFormMouseMove Me
End Sub
Private Sub Tabela()
    '****************************************************************************************************************************
    '                          [Descrição]     [Mascara]        [Tabela.Campo]                    [CampoGrid]
    '****************************************************************************************************************************
    AA = 0:      CpoPdr(AA) = "[Produto       ][C#####-#       ][CadProduto.Codigo               ][Produto       ]"
    AA = AA + 1: CpoPdr(AA) = "[Ativo         ][C              ][CadProduto.Ativo                ][Ativo         ]"
    AA = AA + 1: CpoPdr(AA) = "[Nome          ][L              ][CadProduto.NomeComplementar     ][Nome          ]"
    AA = AA + 1: CpoPdr(AA) = "[Referencia    ][C              ][CadProduto.Capacidade           ][Capacidade    ]"
    AA = AA + 1: CpoPdr(AA) = "[Ean13         ][C############# ][CadProduto.Ean13                ][Ean13         ]"
    AA = AA + 1: CpoPdr(AA) = "[Grupo         ][C#####         ][CadProduto.Grupo                ][Grupo         ]"
    AA = AA + 1: CpoPdr(AA) = "[GrupoNome     ][L              ][CadProdutoGrupo.Nome            ][GrupoNome     ]"
    AA = AA + 1: CpoPdr(AA) = "[Classe        ][C#####         ][CadProduto.Classe               ][Classe        ]"
    AA = AA + 1: CpoPdr(AA) = "[ClasseNome    ][L              ][CadProdutoClasse.Nome           ][ClasseNome    ]"
    AA = AA + 1: CpoPdr(AA) = "[Total         ][N              ][CadProdutoEstoque.Total         ][Total         ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 01    ][N              ][CadProdutoEstoque.Empresa01     ][Empresa01     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 02    ][N              ][CadProdutoEstoque.Empresa02     ][Empresa02     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 03    ][N              ][CadProdutoEstoque.Empresa03     ][Empresa03     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 04    ][N              ][CadProdutoEstoque.Empresa04     ][Empresa04     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 05    ][N              ][CadProdutoEstoque.Empresa05     ][Empresa05     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 06    ][N              ][CadProdutoEstoque.Empresa06     ][Empresa06     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 07    ][N              ][CadProdutoEstoque.Empresa07     ][Empresa07     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 08    ][N              ][CadProdutoEstoque.Empresa08     ][Empresa08     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 09    ][N              ][CadProdutoEstoque.Empresa09     ][Empresa09     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 10    ][N              ][CadProdutoEstoque.Empresa10     ][Empresa10     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 11    ][N              ][CadProdutoEstoque.Empresa11     ][Empresa11     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 12    ][N              ][CadProdutoEstoque.Empresa12     ][Empresa12     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 13    ][N              ][CadProdutoEstoque.Empresa13     ][Empresa13     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 14    ][N              ][CadProdutoEstoque.Empresa14     ][Empresa14     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 15    ][N              ][CadProdutoEstoque.Empresa15     ][Empresa15     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 16    ][N              ][CadProdutoEstoque.Empresa16     ][Empresa16     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 17    ][N              ][CadProdutoEstoque.Empresa17     ][Empresa17     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 18    ][N              ][CadProdutoEstoque.Empresa18     ][Empresa18     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 19    ][N              ][CadProdutoEstoque.Empresa19     ][Empresa19     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 20    ][N              ][CadProdutoEstoque.Empresa20     ][Empresa20     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 21    ][N              ][CadProdutoEstoque.Empresa21     ][Empresa21     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 22    ][N              ][CadProdutoEstoque.Empresa22     ][Empresa22     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 23    ][N              ][CadProdutoEstoque.Empresa23     ][Empresa23     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 24    ][N              ][CadProdutoEstoque.Empresa24     ][Empresa24     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 25    ][N              ][CadProdutoEstoque.Empresa25     ][Empresa25     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 26    ][N              ][CadProdutoEstoque.Empresa26     ][Empresa26     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 27    ][N              ][CadProdutoEstoque.Empresa27     ][Empresa27     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 28    ][N              ][CadProdutoEstoque.Empresa28     ][Empresa28     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 29    ][N              ][CadProdutoEstoque.Empresa29     ][Empresa29     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 30    ][N              ][CadProdutoEstoque.Empresa30     ][Empresa30     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 31    ][N              ][CadProdutoEstoque.Empresa31     ][Empresa31     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 32    ][N              ][CadProdutoEstoque.Empresa32     ][Empresa32     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 33    ][N              ][CadProdutoEstoque.Empresa33     ][Empresa33     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 34    ][N              ][CadProdutoEstoque.Empresa34     ][Empresa34     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 35    ][N              ][CadProdutoEstoque.Empresa35     ][Empresa35     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 36    ][N              ][CadProdutoEstoque.Empresa36     ][Empresa36     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 37    ][N              ][CadProdutoEstoque.Empresa37     ][Empresa37     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 38    ][N              ][CadProdutoEstoque.Empresa38     ][Empresa38     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 39    ][N              ][CadProdutoEstoque.Empresa39     ][Empresa39     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 40    ][N              ][CadProdutoEstoque.Empresa40     ][Empresa40     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 41    ][N              ][CadProdutoEstoque.Empresa41     ][Empresa41     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 42    ][N              ][CadProdutoEstoque.Empresa42     ][Empresa42     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 43    ][N              ][CadProdutoEstoque.Empresa43     ][Empresa43     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 44    ][N              ][CadProdutoEstoque.Empresa44     ][Empresa44     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 45    ][N              ][CadProdutoEstoque.Empresa45     ][Empresa45     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 46    ][N              ][CadProdutoEstoque.Empresa46     ][Empresa46     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 47    ][N              ][CadProdutoEstoque.Empresa47     ][Empresa47     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 48    ][N              ][CadProdutoEstoque.Empresa48     ][Empresa48     ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa 49    ][N              ][CadProdutoEstoque.Empresa49     ][Empresa49     ]"
    AA = AA + 1: CpoPdr(AA) = "[Troca         ][N              ][CadProdutoEstoque.Empresa50     ][Empresa50     ]"
    '****************************************************************************************************************************
    SqlBase = "SELECT " + Chr(13)
    SqlFrom = "FROM " + Chr(13)
    For A = 0 To AA
        AI = InStr(1, CpoPdr(A), "[") + 1: AF = InStr(AI, CpoPdr(A), "]"): AT = AF - AI
        CpoDes(A) = Trim(Mid(CpoPdr(A), AI, AT))
        AI = InStr(AF, CpoPdr(A), "[") + 1: AF = InStr(AI, CpoPdr(A), "]"): AT = AF - AI
        CpoMas(A) = Trim(Mid(CpoPdr(A), AI, AT))
        AI = InStr(AF, CpoPdr(A), "[") + 1: AF = InStr(AI, CpoPdr(A), "]"): AT = AF - AI
        CpoTab(A) = Trim(Mid(CpoPdr(A), AI, AT))
        Tabels = Left(CpoTab(A), InStr(CpoTab(A), ".") - 1)
        AI = InStr(AF, CpoPdr(A), "[") + 1: AF = InStr(AI, CpoPdr(A), "]"): AT = AF - AI
        CpoGrd = Trim(Mid(CpoPdr(A), AI, AT))
        SqlBase = SqlBase + " " + CpoTab(A) + " AS " + CpoGrd
        If AA <> A Then SqlBase = SqlBase + "," + Chr(13) Else SqlBase = SqlBase + " " + Chr(13)
    Next A
    SqlFrom = SqlFrom + " CadProduto, " + Chr(13)
    SqlFrom = SqlFrom + " CadProdutoClasse, " + Chr(13)
    SqlFrom = SqlFrom + " CadProdutoGrupo, " + Chr(13)
    SqlFrom = SqlFrom + " CadProdutoEstoque" + Chr(13)
    SqlJoin = "WHERE " + Chr(13)
    SqlJoin = SqlJoin + " CadProduto.Classe = CadProdutoClasse.Codigo " + Chr(13)
    SqlJoin = SqlJoin + " AND " + Chr(13)
    SqlJoin = SqlJoin + " CadProduto.Grupo = CadProdutoGrupo.Codigo " + Chr(13)
    SqlJoin = SqlJoin + " AND " + Chr(13)
    SqlJoin = SqlJoin + " CadProduto.Codigo = CadProdutoEstoque.Codigo " + Chr(13)
    If InStr(UCase(SqlJoin), "WHERE") <> 0 Then
        SqlWhere = "AND"
    Else
        SqlWhere = "WHERE"
    End If
    SqlBase = SqlBase + " " + SqlFrom + " " + SqlJoin
    SqlSelecionado = SqlBase
End Sub
Private Sub DispGrid()
    If DBGrid1.Col < 0 Then DBGrid1.Col = 0
    If DBGrid1.SelEndCol < 0 Then
        SelCol = CpoDes(DBGrid1.Col)
        SelCpo = CpoTab(DBGrid1.Col)
        SelMas = CpoMas(DBGrid1.Col)
    Else
        SelCol = CpoDes(DBGrid1.SelEndCol)
        SelCpo = CpoTab(DBGrid1.SelEndCol)
        SelMas = CpoMas(DBGrid1.SelEndCol)
    End If
    If CmdOrdem.Visible = True Then
        LblOrdem.Caption = UCase(Mid(SelCol, 1, 1)) + LCase(Mid(SelCol, 2, 8))
    Else
        LblOpcao = SelCol + " :"
    End If
    '****************************************************************************************************************************
    On Error GoTo 50
    If CmdFiltrar.Visible = False Then
        DBGrid1.SetFocus
        Exit Sub
    End If
50
    On Error GoTo 0
    '****************************************************************************************************************************
    If Left(SelMas, 1) = "L" Then
        LblParte.Visible = True
        TxtParte.Visible = True
    Else
        LblParte.Visible = False
        TxtParte.Visible = False
    End If
    On Error GoTo 100
    TxtInicial = "": TxtFinal = "": TxtParte = ""
    '****************************************************************************************************************************
    SQL = "SELECT Min(" + SelCpo + ") AS " + Mid(SelCpo, InStr(SelCpo, ".") + 1) + " " + SqlFrom + " " + SqlJoin
    Set TblSicAgenda = AbreTabela.SqlSELECT(SQL)
    TxtInicial = Trim(TblSicAgenda(Mid(SelCpo, InStr(SelCpo, ".") + 1)))
    Set TblSicAgenda = Nothing
    If Left(SelMas, 1) = "D" Then MascMsg$ = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
    '****************************************************************************************************************************
    SQL = "SELECT Max(" + SelCpo + ") AS " + Mid(SelCpo, InStr(SelCpo, ".") + 1) + " " + SqlFrom + " " + SqlJoin
    Set TblSicAgenda = AbreTabela.SqlSELECT(SQL)
    TxtFinal = Trim(TblSicAgenda(Mid(SelCpo, InStr(SelCpo, ".") + 1)))
    Set TblSicAgenda = Nothing
    If Left(SelMas, 1) = "D" Then MascMsg$ = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtFinal: Mascara: TxtFinal = MascRet
    '****************************************************************************************************************************
100
    If TxtParte.Visible = True Then
        TxtParte.SetFocus
    Else
        TxtInicial.SetFocus
    End If
End Sub
Private Sub TxtParte_(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtParte_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then
        KeyAscii = 0
        CmdFiltrar.SetFocus
    End If
    If KeyAscii = 27 Then
        KeyAscii = 0
        Transfere
    End If
End Sub
Private Sub TxtParte_Click()
    On Error Resume Next
    CmdFiltrar.Visible = True
    CmdOrdem.Visible = False
    CmdOrdemDes.Visible = False
    LblOrdem.Visible = False
    StartGrid
    DispGrid
    TxtParte.SetFocus
End Sub
Private Sub TxtParte_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If CmdFiltrar.Visible = False Then
        TxtParte.ToolTipText = "CLICAR PARA UMA NOVA ANALISE"
    Else
        TxtParte.ToolTipText = ""
    End If
End Sub
Private Sub TxtInicial_Click()
    CmdFiltrar.Visible = True
    CmdOrdem.Visible = False
    CmdOrdemDes.Visible = False
    LblOrdem.Visible = False
    StartGrid
    TxtInicial.SetFocus
End Sub
Private Sub TxtInicial_GotFocus()
    If Left(SelMas, 1) = "D" Then MascMsg$ = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
    TxtInicial.SelStart = 0
    TxtInicial.SelLength = Len(TxtInicial)
End Sub
Private Sub TxtInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtInicial_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then
        KeyAscii = 0
        If SelMas = "L" Then Exit Sub
        MascTip = Mid(SelMas, 2, Len(SelMas) - 1)
        If (Left(SelMas, 1) = "C" Or Left(SelMas, 1) = "D") And Len(SelMas) > 1 Then
            If Right(SelMas, 2) = "-D" Then
                If Left(Right(TxtInicial, 2), 1) = "-" Then TxtInicial = Left(TxtInicial, Len(TxtInicial) - 2)
                MascTip = Mid(SelMas, 2, Len(SelMas) - 3)
            End If
            MascMsg$ = "Nao": MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
        End If
        TxtFinal = TxtInicial
        SendKeys "{TAB}"
    End If
    If KeyAscii = 27 Then
        KeyAscii = 0
        Transfere
    End If
End Sub
Private Sub TxtInicial_LostFocus()
    If TxtInicial = "" Then Exit Sub
    If SelMas = "L" Then Exit Sub
    MascTip = Mid(SelMas, 2, Len(SelMas) - 1)
    If (Left(SelMas, 1) = "C" Or Left(SelMas, 1) = "D") And Len(SelMas) > 1 Then
        If Right(SelMas, 2) = "-D" Then
            If Left(Right(TxtInicial, 2), 1) = "-" Then TxtInicial = Left(TxtInicial, Len(TxtInicial) - 2)
            MascTip = Mid(SelMas, 2, Len(SelMas) - 3)
        End If
        MascMsg$ = "Nao": MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
        If Right(SelMas, 2) = "-D" Then
            CodDac = TxtInicial: CalcDac: TxtInicial = CodDac
        End If
    End If
End Sub
Private Sub TxtInicial_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If CmdFiltrar.Visible = False Then
        TxtInicial.ToolTipText = "CLICAR PARA UMA NOVA ANALISE"
    Else
        TxtInicial.ToolTipText = ""
    End If
End Sub
Private Sub TxtFinal_GotFocus()
    If Left(SelMas, 1) = "D" Then MascMsg$ = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtFinal: Mascara: TxtFinal = MascRet
    TxtFinal.SelStart = 0
    TxtFinal.SelLength = Len(TxtFinal)
End Sub
Private Sub TxtFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFinal_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then
        KeyAscii = 0
        CmdFiltrar_Click
        Exit Sub
    End If
    If KeyAscii = 27 Then
        KeyAscii = 0
        Transfere
    End If
End Sub
Private Sub TxtFinal_LostFocus()
    If TxtFinal = "" Then Exit Sub
    If SelMas = "L" Then Exit Sub
    MascTip = Mid(SelMas, 2, Len(SelMas) - 1)
    If (Left(SelMas, 1) = "C" Or Left(SelMas, 1) = "D") And Len(SelMas) > 1 Then
        If Right(SelMas, 2) = "-D" Then
            If Left(Right(TxtFinal, 2), 1) = "-" Then TxtFinal = Left(TxtFinal, Len(TxtFinal) - 2)
            MascTip = Mid(SelMas, 2, Len(SelMas) - 3)
        End If
        MascMsg$ = "Nao": MascCpo = TxtFinal: Mascara: TxtFinal = MascRet
        If Right(SelMas, 2) = "-D" Then
            CodDac = TxtFinal: CalcDac: TxtFinal = CodDac
        End If
    End If
    If (Left(SelMas, 1) <> "D" And TxtFinal < TxtInicial) Then
        MsgBox UCase(SelCol + " inicial Maior que " + SelCol + " final"), vbInformation, "Atenção !!!"
        TxtInicial.SetFocus
    End If
    If Left(SelMas, 1) = "D" Then
        If CDate(TxtFinal) < CDate(TxtInicial) Then
            MsgBox UCase(SelCol + " inicial Maior que " + SelCol + " final"), vbInformation, "Atenção !!!"
            TxtInicial.SetFocus
        End If
    End If
End Sub
Private Sub TxtFinal_Click()
    CmdFiltrar.Visible = True
    CmdOrdem.Visible = False
    CmdOrdemDes.Visible = False
    LblOrdem.Visible = False
    StartGrid
    TxtFinal.SetFocus
End Sub
Private Sub TxtFinal_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If CmdFiltrar.Visible = False Then
        TxtFinal.ToolTipText = "CLICAR PARA UMA NOVA ANALISE"
    Else
        TxtFinal.ToolTipText = ""
    End If
End Sub
Private Sub CmdFiltrar_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    DBGrid1.ToolTipText = "TRANSFERIR  [Enter ou Esc]    FILTRO DINÂMICO [Marcar e Clique Duplo]"
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then
        KeyAscii = 0
        CmdFiltrar_Click
        Exit Sub
    End If
End Sub
Private Sub CmdFiltrar_Click()
    Screen.MousePointer = vbHourglass
    CmdFiltrar.Visible = False
    SQL = SqlSelecionado
    If Left(SelMas, 1) = "L" Then
        If TxtParte = "" And TxtInicial = "" And TxtFinal = "" Then
            TxtInicial.SetFocus
            CmdOrdem.Visible = False
            CmdOrdemDes.Visible = False
            LblOrdem.Visible = False
            CmdFiltrar.Visible = True
            GoTo 200
        End If
        SQL = SQL + " " + SqlWhere + " "
        If TxtParte <> "" Then SQL = SQL + SelCpo + " LIKE " + AspTip + "%" + TxtParte + "%" + AspTip
        If TxtInicial <> "" And TxtFinal <> "" Then
            If TxtParte <> "" Then SQL = SQL + " AND "
            SQL = SQL + SelCpo + " >= " + AspTip + TxtInicial + AspTip + " AND " + SelCpo + " <= " + AspTip + TxtFinal + AspTip
        End If
        GoTo 100
    End If
    If Left(SelMas, 1) = "D" Then
        MascMsg$ = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtInicial: Mascara
        If MascRetSql = "" Then GoTo 100
        MascRetSqlInicial = MascRetSql
        MascMsg$ = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtFinal: Mascara
        If MascRetSql = "" Then GoTo 100
        MascRetSqlFinal = MascRetSql
        SQL = SQL + " " + SqlWhere + " " + SelCpo + " >= " + MascRetSqlInicial + " AND " + SelCpo + " <= " + MascRetSqlFinal
        GoTo 100
    End If
    If Left(SelMas, 1) = "N" Then
        MascTip = "99999999999999#.##########": MascCpo = TxtInicial: Mascara
        MascRetInicial = Trim(MascRet)
        MascTip = "99999999999999#.##########": MascCpo = TxtFinal: Mascara
        MascRetFinal = Trim(MascRet)
        SQL = SQL + " " + SqlWhere + " " + SelCpo + " >= " + MascRetInicial + " AND " + SelCpo + " <= " + MascRetFinal
        GoTo 100
    End If
    SQL = SQL + " " + SqlWhere + " " + SelCpo + " >= " + AspTip + TxtInicial + AspTip + " AND " + SelCpo + " <= " + AspTip + TxtFinal + AspTip
100
    SqlSelecionado = SQL
    Data1.RecordSource = SQL + " ORDER BY " + SelCpo
    Data1.Refresh
    TxtParte = ""
    TxtInicial = ""
    TxtFinal = ""
    CmdOrdem.Visible = True
    CmdOrdemDes.Visible = True
    LblOrdem.Visible = True
200
    Screen.MousePointer = 0
End Sub
Private Sub DBGrid1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If CmdFiltrar.Visible = False Then
        DBGrid1.ToolTipText = "FILTRO DINÂMICO [Marcar e Clique Duplo]"
    Else
        DBGrid1.ToolTipText = "SELEÇÃO DO FILTRO [Clique no cabeçalho]"
    End If
End Sub
Private Sub DBGrid1_DblClick()
    On Error GoTo 1000
    If DBGrid1.Col < 0 Then Exit Sub
    Screen.MousePointer = vbHourglass
    SQL = SqlSelecionado
    Cpo = AspTip + DBGrid1.Columns(DBGrid1.Col) + AspTip
    SelMas = CpoMas(DBGrid1.Col)
    SelCpo = CpoTab(DBGrid1.Col)
    If Left(SelMas, 1) = "N" Then
        MascTip = "99999999999999#.##########": MascCpo = DBGrid1.Columns(DBGrid1.Col): Mascara
        Cpo = Trim(MascRet)
    End If
    If Left(SelMas, 1) = "D" Then
        MascMsg$ = "Nao": MascTip = "##/##/####": MascCpo = DBGrid1.Columns(DBGrid1.Col): Mascara
        Cpo = MascRetSql
    End If
    SQL = SQL + " AND " + SelCpo + " = " + Cpo
    SqlSelecionado = SQL
    Data1.RecordSource = SQL + " ORDER BY " + SelCpo
    Data1.Refresh
1000
End Sub
Private Sub DBGrid1_GotFocus()
    DispGrid
End Sub
Private Sub DBGrid1_KeyDown(KeyCode As Integer, Shift As Integer)
    If (KeyCode = vbKeyUp Or KeyCode = vbKeyDown Or KeyCode = vbKeyLeft Or KeyCode = vbKeyRight) And DBGrid1.SelEndCol >= 0 Then
        DBGrid1.SelEndCol = -1
    End If
End Sub
Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 27
    End If
    If KeyAscii = 27 Then
        Transfere
    End If
    KeyAscii = 0
End Sub
Private Sub DBGrid1_HeadClick(ByVal ColIndex As Integer)
    DispGrid
End Sub
Private Sub DBGrid1_Click()
    If DBGrid1.Col < 0 Then
        DBGrid1.Col = 0
    End If
    DisplayDados
End Sub
Private Sub DisplayDados()
    On Error GoTo 1000
    LblDesc1.Caption = DBGrid1.Columns(0) + " " + DBGrid1.Columns(1) + " " + DBGrid1.Columns(2) + " " + DBGrid1.Columns(3)
    LblDesc2.Caption = DBGrid1.Columns(4) + " " + DBGrid1.Columns(5) + " " + DBGrid1.Columns(6) + " " + DBGrid1.Columns(7)
    LblDesc3(0).Caption = "LOJAS   :"
    LblDesc3(1).Caption = " "
    For A = 1 To 49
        If Empr(A) = True Then
            LblDesc3(1).Caption = LblDesc3(1).Caption + MFormat(A, "   ##") + " "
        End If
    Next A
    LblDesc3(1).Caption = LblDesc3(1).Caption + "  TROCA"
    LblDesc3(1).Caption = LblDesc3(1).Caption + "   TOTAL"
    If DBGrid1.Columns(0) = "" Then Exit Sub
    '****************************************************************************************************************************
    'ANALISE ON LINE
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Prod = DBGrid1.Columns(0)
    DtMin = Format(CDate(TblWorkEmp("Data") - 89), "DD/MM/YYYY")
    DtMax = TblWorkEmp("Data")
    Registro = "0000000000"
    '****************************************************************************************************************************
    SQL = "SELECT Empresa " + Chr(13)
    SQL = SQL + " FROM SicPedAnaliseEmpresa" + Chr(13)
    SQL = SQL + " WHERE Produto = " + MSqlStr(Prod) + Chr(13)
    SQL = SQL + " AND Inicio = " + MSqlDat(DtMin) + Chr(13)
    SQL = SQL + " AND Termino = " + MSqlDat(DtMax)
    Set TblConsAnaliseRes = AbreTabela.SqlSELECT(SQL)
    If TblConsAnaliseRes.EOF Then
        LblAnalise.Visible = True: ImgAnalise.Top = 200
        FraAnalise.Visible = True: DoEvents
        SQL = "DELETE SicPedAnalise" + Chr(13)
        SQL = SQL + " WHERE Produto = " + MSqlStr(Prod) + Chr(13)
        SQL = SQL + " AND Registro = " + MSqlStr(Registro) + Chr(13)
        SQL = SQL + " AND TipoCod <= " + MSqlStr("50") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblConsAnaliseRes = Nothing
    '****************************************************************************************************************************
    Call SicAnalise(Registro, Prod, DtMin, DtMax)
    '****************************************************************************************************************************
    FraAnalise.Visible = False: DoEvents
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Dim Est(50) As Double
    Dim Dem(50) As Double
    Dim Dis(50) As Double
    Dim Adm(50) As Double
    Dim Upd(50) As Double
    Dim Com(50) As Double
    Dim Ven(50) As Double
    Dim Dev(50) As Double
    For A = 1 To 50
        Est(A) = 0
        Dem(A) = 0
        Dis(A) = 0
        Adm(A) = 0
        Upd(A) = 0
        Com(A) = 0
        Ven(A) = 0
        Dev(A) = 0
    Next A
    For A = 1 To 50
        If Empr(A) = True Then
            Est(A) = MVal(DBGrid1.Columns(A + 9))
        End If
    Next A
    SQL = "SELECT Inicio,Termino,Empresa,Demanda,Andamento,UltimoPedidoQtd,Compras,Venda,Devolucao FROM SicPedAnaliseEmpresa WHERE  Produto = " + MSqlStr(DBGrid1.Columns(0))
    Set TblDemanda = AbreTabela.SqlSELECT(SQL)
    If Not (TblDemanda.EOF) Then
        TblDemanda.MoveFirst
        LblDesc3(0).ToolTipText = " ANALISADO ENTRE : " + Format(TblDemanda("Inicio"), "DD/MM/YYYY") + " A " + Format(TblDemanda("Termino"), "DD/MM/YYYY")
        LblEstoque(0).ToolTipText = "ESTOQUE ATUALIZADO ATÉ " + Format(Date, "DD/MM/YYYY")
        LblDemanda(0).ToolTipText = LblDesc3(0).ToolTipText
        LblDisponivel(0).ToolTipText = "BASE ESTOQUE DE " + Format(Date, "DD/MM/YYYY") + " DIVIDIDO PELA DEMANDA DE " + Format(TblDemanda("Inicio"), "DD/MM/YYYY") + " A " + Format(TblDemanda("Termino"), "DD/MM/YYYY")
        LblCompra(0).ToolTipText = LblDesc3(0).ToolTipText
        LblUltPedido(0).ToolTipText = LblDesc3(0).ToolTipText
        LblAndamento(0).ToolTipText = LblDesc3(0).ToolTipText
        LblVenda(0).ToolTipText = LblDesc3(0).ToolTipText
        LblDesc3(1).ToolTipText = LblDesc3(0).ToolTipText
        LblEstoque(1).ToolTipText = LblEstoque(0).ToolTipText
        LblDemanda(1).ToolTipText = LblDemanda(0).ToolTipText
        LblDisponivel(1).ToolTipText = LblDisponivel(0).ToolTipText
        LblCompra(1).ToolTipText = LblCompra(0).ToolTipText
        LblUltPedido(1).ToolTipText = LblDesc3(0).ToolTipText
        LblAndamento(1).ToolTipText = LblAndamento(0).ToolTipText
        LblVenda(1).ToolTipText = LblVenda(0).ToolTipText
        LblDevolucao(1).ToolTipText = LblDevolucao(0).ToolTipText
        While Not (TblDemanda.EOF)
            Dem(TblDemanda("Empresa")) = TblDemanda("Demanda")
            Adm(TblDemanda("Empresa")) = TblDemanda("Andamento")
            Upd(TblDemanda("Empresa")) = TblDemanda("UltimoPedidoQtd")
            Com(TblDemanda("Empresa")) = TblDemanda("Compras")
            Ven(TblDemanda("Empresa")) = TblDemanda("Venda")
            Dev(TblDemanda("Empresa")) = TblDemanda("Devolucao")
            If Int(TblDemanda("Demanda") * 10 + 0.5) <> 0 Then
                Dis(TblDemanda("Empresa")) = (Est(TblDemanda("Empresa")) / Int(TblDemanda("Demanda") * 10 + 0.5)) * 10
            Else
                Dis(TblDemanda("Empresa")) = 0
            End If
            TblDemanda.MoveNext
        Wend
    End If
    Set TblDemanda = Nothing
    '****************************************************************************************************************************
    LblEstoque(0).Caption = "QUANT   :"
    LblEstoque(1).Caption = ""
    For A = 1 To 49
        If Empr(A) = True Then
            LblEstoque(1).Caption = LblEstoque(1).Caption + MFormat(DBGrid1.Columns(A + 9), "99999#")
        End If
    Next A
    LblEstoque(1).Caption = LblEstoque(1).Caption + MFormat(DBGrid1.Columns(A + 9), "9999999#")
    LblEstoque(1).Caption = LblEstoque(1).Caption + MFormat(DBGrid1.Columns(9), "9999999#")
    '****************************************************************************************************************************
    LblDemanda(0).Caption = "DEMAN   : "
    LblDemanda(1).Caption = ""
    Tot = 0
    For A = 1 To 49
        If Empr(A) = True Then
            LblDemanda(1).Caption = LblDemanda(1).Caption + MFormat(Dem(A), "999#.#")
            Tot = Tot + Dem(A)
        End If
    Next A
    LblDemanda(1).Caption = LblDemanda(1).Caption + "        "
    LblDemanda(1).Caption = LblDemanda(1).Caption + MFormat(Tot, "99999#.#")
    '****************************************************************************************************************************
    LblDisponivel(0).Caption = "DISPON  :"
    LblDisponivel(1).Caption = ""
    If Tot <> 0 Then
        Tot = MVal(DBGrid1.Columns(8)) / Tot
    Else
        Tot = 0
    End If
    For A = 1 To 49
        If Empr(A) = True Then
            LblDisponivel(1).Caption = LblDisponivel(1).Caption + MFormat(Dis(A), "99999#")
        End If
    Next A
    LblDisponivel(1).Caption = LblDisponivel(1).Caption + "        "
    LblDisponivel(1).Caption = LblDisponivel(1).Caption + MFormat(Tot, "9999999#")
    '****************************************************************************************************************************
    LblCompra(0).Caption = "COMPRA  :"
    LblCompra(1).Caption = ""
    Tot = 0
    For A = 1 To 49
        If Empr(A) = True Then
            LblCompra(1).Caption = LblCompra(1).Caption + MFormat(Com(A), "99999#")
            Tot = Tot + Com(A)
        End If
    Next A
    LblCompra(1).Caption = LblCompra(1).Caption + "          "
    LblCompra(1).Caption = LblCompra(1).Caption + MFormat(Tot, "99999#")
    '****************************************************************************************************************************
    LblUltPedido(0).Caption = "ULTPED  :"
    LblUltPedido(1).Caption = ""
    Tot = 0
    For A = 1 To 49
        If Empr(A) = True Then
            LblUltPedido(1).Caption = LblUltPedido(1).Caption + MFormat(Upd(A), "99999#")
            Tot = Tot + Upd(A)
        End If
    Next A
    LblUltPedido(1).Caption = LblUltPedido(1).Caption + "          "
    LblUltPedido(1).Caption = LblUltPedido(1).Caption + MFormat(Tot, "99999#")
    '****************************************************************************************************************************
    LblAndamento(0).Caption = "ANDAM.  :"
    LblAndamento(1).Caption = ""
    Tot = 0
    For A = 1 To 49
        If Empr(A) = True Then
            LblAndamento(1).Caption = LblAndamento(1).Caption + MFormat(Adm(A), "99999#")
            Tot = Tot + Adm(A)
        End If
    Next A
    LblAndamento(1).Caption = LblAndamento(1).Caption + "          "
    LblAndamento(1).Caption = LblAndamento(1).Caption + MFormat(Tot, "99999#")
    '****************************************************************************************************************************
    LblVenda(0).Caption = "VENDAS  :"
    LblVenda(1).Caption = ""
    Tot = 0
    For A = 1 To 49
        If Empr(A) = True Then
            LblVenda(1).Caption = LblVenda(1).Caption + MFormat(Ven(A), "99999#")
            Tot = Tot + Ven(A)
        End If
    Next A
    LblVenda(1).Caption = LblVenda(1).Caption + "          "
    LblVenda(1).Caption = LblVenda(1).Caption + MFormat(Tot, "99999#")
    '****************************************************************************************************************************
    LblDevolucao(0).Caption = "DEVOL.  :"
    LblDevolucao(1).Caption = ""
    Tot = 0
    For A = 1 To 49
        If Empr(A) = True Then
            LblDevolucao(1).Caption = LblDevolucao(1).Caption + MFormat(Dev(A), "99999#")
            Tot = Tot + Dev(A)
        End If
    Next A
    LblDevolucao(1).Caption = LblDevolucao(1).Caption + "          "
    LblDevolucao(1).Caption = LblDevolucao(1).Caption + MFormat(Tot, "99999#")
    '****************************************************************************************************************************
1000
    Screen.MousePointer = 0
    DoEvents
End Sub
Private Sub DBGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    DispGrid
    On Error GoTo 1000
    If DBGrid1.Col < 0 Then Exit Sub
    DisplayDados
1000
End Sub
Private Sub CmdOrdem_Click()
    Screen.MousePointer = vbHourglass
    Data1.RecordSource = SqlSelecionado + " ORDER BY " + SelCpo
    Data1.Refresh
    Screen.MousePointer = 0
End Sub
Private Sub CmdOrdemDes_Click()
    Screen.MousePointer = vbHourglass
    Data1.RecordSource = SqlSelecionado + " ORDER BY " + SelCpo + " Desc"
    Data1.Refresh
    Screen.MousePointer = 0
End Sub
Private Sub CmdOrdem_KeyPress(KeyAscii As Integer)
    CmdOrdem_Click
End Sub
Private Sub CmdOrdemDes_KeyPress(KeyAscii As Integer)
    CmdOrdem_Click
End Sub
Private Sub Transfere()
    On Error Resume Next
    Transfer = DBGrid1.Columns(FocoCol)
    FocoCol = 0
    Unload Me
End Sub
Private Sub CmdSair_Click()
    Unload Me
End Sub
Private Sub StartGrid()
    LblAnalise.Visible = False: ImgAnalise.Top = 480
    FraAnalise.Visible = True: DoEvents
    If TxtInicial = "" And TxtFinal = "" Then
        DispGrid
    End If
    SqlSelecionado = SqlBase
End Sub
Private Sub CalcDac()
    Calcular = 0: WZA = Left(CodDac, 5)
    For AA = 1 To Len(WZA)
        Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
    Next AA
    DACR = Calcular - Fix(Calcular / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
    CodDac = Left(CodDac, 5) + "-" + Right(Str(Calcular), 1)
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    ControlFormOk = False
End Sub
