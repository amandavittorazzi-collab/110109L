VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form FrmGridCobDocNc 
   Caption         =   "Consulta do Cadastro de Documentos - NADA CONSTA"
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
   Icon            =   "FrmGridCobDocNc.frx":0000
   LinkTopic       =   "Form7"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Timer Timer1 
      Interval        =   500
      Left            =   450
      Top             =   6210
   End
   Begin VB.Frame FraMotivo 
      BackColor       =   &H000000FF&
      Height          =   3255
      Left            =   1110
      TabIndex        =   27
      Top             =   840
      Width           =   9885
      Begin VB.Image CmdClienteOk 
         BorderStyle     =   1  'Fixed Single
         Height          =   885
         Left            =   8580
         Picture         =   "FrmGridCobDocNc.frx":030A
         Stretch         =   -1  'True
         ToolTipText     =   "Abrir Cadastro de Cliente"
         Top             =   1800
         Width           =   945
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackColor       =   &H000000FF&
         Caption         =   "Cadastro Cliente"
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
         Height          =   210
         Left            =   8340
         TabIndex        =   32
         Top             =   2730
         Width           =   1380
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackColor       =   &H000000FF&
         Caption         =   "Fechar Janela"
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
         Height          =   210
         Left            =   8490
         TabIndex        =   31
         Top             =   1260
         Width           =   1125
      End
      Begin VB.Image CmdMotivoOk 
         BorderStyle     =   1  'Fixed Single
         Height          =   885
         Left            =   8580
         Picture         =   "FrmGridCobDocNc.frx":0614
         Stretch         =   -1  'True
         ToolTipText     =   "Fechar Janela"
         Top             =   330
         Width           =   945
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H000000FF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "INFORMAÇÕES DO DEPARTAMENTO CRÉDITO E COBRANÇA"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   100
         TabIndex        =   30
         Top             =   120
         Width           =   8100
      End
      Begin VB.Label LblMotivoDescricaoObs 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00000000&
         Height          =   1365
         Left            =   100
         TabIndex        =   29
         Top             =   1800
         Width           =   8100
      End
      Begin VB.Label LblMotivoDescricao 
         BackColor       =   &H00C0C0FF&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00000000&
         Height          =   1365
         Left            =   100
         TabIndex        =   28
         Top             =   420
         Width           =   8100
      End
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   90
      Top             =   2820
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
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
   Begin Threed.SSFrame SSFrame1 
      Height          =   915
      Left            =   30
      TabIndex        =   13
      Top             =   3810
      Width           =   11385
      _Version        =   65536
      _ExtentX        =   20082
      _ExtentY        =   1614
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
      Begin VB.Label LblDados 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Dados"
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
         Height          =   210
         Left            =   5445
         TabIndex        =   19
         Top             =   660
         Width           =   525
      End
      Begin VB.Label LblEndereco 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Endereco"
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
         Height          =   210
         Left            =   5235
         TabIndex        =   17
         Top             =   420
         Width           =   795
      End
      Begin VB.Label LblNome 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Nome"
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
         Height          =   210
         Left            =   5460
         TabIndex        =   15
         Top             =   180
         Width           =   495
      End
   End
   Begin VB.TextBox TxtCnpjCpf 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   375
      Left            =   4800
      MaxLength       =   14
      TabIndex        =   4
      Top             =   5940
      Width           =   3960
   End
   Begin Threed.SSFrame FraSaldo 
      Height          =   615
      Left            =   60
      TabIndex        =   7
      Top             =   4710
      Width           =   11355
      _Version        =   65536
      _ExtentX        =   20029
      _ExtentY        =   1085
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
      Begin VB.Label TotalVista 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1170
         TabIndex        =   11
         Top             =   200
         Width           =   1695
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "A Vista:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   345
         Left            =   180
         TabIndex        =   10
         Top             =   195
         Width           =   975
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Limite:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   345
         Left            =   5985
         TabIndex        =   12
         Top             =   195
         Width           =   855
      End
      Begin VB.Label TotalLimite 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   350
         Left            =   6840
         TabIndex        =   14
         Top             =   200
         Width           =   1695
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "A Prazo:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   345
         Left            =   3090
         TabIndex        =   8
         Top             =   195
         Width           =   1065
      End
      Begin VB.Label TotalAberto 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   4170
         TabIndex        =   9
         Top             =   200
         Width           =   1695
      End
      Begin VB.Label TotalSaldo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   350
         Left            =   9600
         TabIndex        =   18
         Top             =   200
         Width           =   1695
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Saldo:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   345
         Left            =   8775
         TabIndex        =   16
         Top             =   195
         Width           =   825
      End
   End
   Begin MSDataGridLib.DataGrid DBGrid1 
      Bindings        =   "FrmGridCobDocNc.frx":0EDE
      Height          =   3405
      Left            =   30
      TabIndex        =   6
      Top             =   30
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   6006
      _Version        =   393216
      AllowUpdate     =   0   'False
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
      ColumnCount     =   18
      BeginProperty Column00 
         DataField       =   "LOJA"
         Caption         =   "Lj"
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
         DataField       =   "DOCUMENTO"
         Caption         =   "Documto"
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
         DataField       =   "ESPECIE"
         Caption         =   "Esp"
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
         DataField       =   "BANCO"
         Caption         =   "Bco"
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
         DataField       =   "AGENCIA"
         Caption         =   "Agencia"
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
         DataField       =   "EMISSAO"
         Caption         =   "Emissão"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   "VENCIMENTO"
         Caption         =   "Vencimento"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   "PAGAMENTO"
         Caption         =   "Pagamento"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column08 
         DataField       =   "LIBERACAO"
         Caption         =   "Liberação"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column09 
         DataField       =   "VALOR"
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
      BeginProperty Column10 
         DataField       =   "NOME"
         Caption         =   "Nome do Cheque"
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
         DataField       =   "RESPONSAVEL"
         Caption         =   "Respons"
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
         DataField       =   "NOMERESP"
         Caption         =   "Nome do Responsável"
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
      BeginProperty Column13 
         DataField       =   "COBRADOR"
         Caption         =   "Cobr"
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
      BeginProperty Column14 
         DataField       =   "NOMCOBR"
         Caption         =   "Local de Cobrança"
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
      BeginProperty Column15 
         DataField       =   "Ficha"
         Caption         =   "Ficha"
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
      BeginProperty Column16 
         DataField       =   "ALINEA"
         Caption         =   "Alin"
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
      BeginProperty Column17 
         DataField       =   "REGISTRO"
         Caption         =   "Registro"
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
         BeginProperty Column00 
            Alignment       =   2
            ColumnWidth     =   269,858
         EndProperty
         BeginProperty Column01 
            Alignment       =   2
            ColumnWidth     =   1035,213
         EndProperty
         BeginProperty Column02 
            Alignment       =   2
            ColumnWidth     =   360
         EndProperty
         BeginProperty Column03 
            Alignment       =   2
            ColumnWidth     =   420,095
         EndProperty
         BeginProperty Column04 
            Alignment       =   2
            ColumnWidth     =   764,787
         EndProperty
         BeginProperty Column05 
            Alignment       =   2
            ColumnWidth     =   840,189
         EndProperty
         BeginProperty Column06 
            Alignment       =   2
            ColumnWidth     =   929,764
         EndProperty
         BeginProperty Column07 
            Alignment       =   2
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column08 
            Alignment       =   2
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column09 
            Alignment       =   1
            ColumnWidth     =   1395,213
         EndProperty
         BeginProperty Column10 
            ColumnWidth     =   2025,071
         EndProperty
         BeginProperty Column11 
            Alignment       =   2
            ColumnWidth     =   870,236
         EndProperty
         BeginProperty Column12 
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column13 
            Alignment       =   2
            ColumnWidth     =   420,095
         EndProperty
         BeginProperty Column14 
            ColumnWidth     =   2160
         EndProperty
         BeginProperty Column15 
            Alignment       =   2
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column16 
            Alignment       =   2
            ColumnWidth     =   360
         EndProperty
         BeginProperty Column17 
            Alignment       =   2
            ColumnWidth     =   1200,189
         EndProperty
      EndProperty
   End
   Begin Threed.SSCommand CmdSair 
      Height          =   795
      Left            =   10620
      TabIndex        =   5
      ToolTipText     =   "FECHAR E SAIR"
      Top             =   5500
      Width           =   855
      _Version        =   65536
      _ExtentX        =   1499
      _ExtentY        =   1411
      _StockProps     =   78
      Caption         =   "Sair"
      BevelWidth      =   1
      Picture         =   "FrmGridCobDocNc.frx":0EF2
   End
   Begin VB.TextBox TxtCartao 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   375
      Left            =   870
      MaxLength       =   7
      TabIndex        =   1
      Top             =   5940
      Width           =   1470
   End
   Begin Threed.SSCommand CmdHistorico 
      Height          =   795
      Left            =   8800
      TabIndex        =   20
      ToolTipText     =   "DOCUMENTOS ABERTO"
      Top             =   5500
      Width           =   855
      _Version        =   65536
      _ExtentX        =   1499
      _ExtentY        =   1411
      _StockProps     =   78
      Caption         =   "C/Histórico"
      BevelWidth      =   1
      Picture         =   "FrmGridCobDocNc.frx":120C
   End
   Begin Threed.SSCommand CmdSHistorico 
      Height          =   795
      Left            =   8800
      TabIndex        =   22
      ToolTipText     =   "TODOS OS DOCUMENTOS"
      Top             =   5500
      Width           =   855
      _Version        =   65536
      _ExtentX        =   1499
      _ExtentY        =   1411
      _StockProps     =   78
      Caption         =   "S/Histórico"
      BevelWidth      =   1
      Picture         =   "FrmGridCobDocNc.frx":1526
   End
   Begin Threed.SSCommand CmdImprimir 
      Height          =   795
      Left            =   9720
      TabIndex        =   21
      ToolTipText     =   "IMPRIMIR SOMENTE EM ABERTO"
      Top             =   5500
      Width           =   855
      _Version        =   65536
      _ExtentX        =   1499
      _ExtentY        =   1411
      _StockProps     =   78
      Caption         =   "Imprimir"
      BevelWidth      =   1
      Picture         =   "FrmGridCobDocNc.frx":1840
   End
   Begin Crystal.CrystalReport Imprimir 
      Left            =   30
      Top             =   6120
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
   Begin Threed.SSCommand CmdOrdem 
      Height          =   345
      Left            =   30
      TabIndex        =   33
      ToolTipText     =   "CRESCENTE"
      Top             =   3450
      Width           =   375
      _Version        =   65536
      _ExtentX        =   661
      _ExtentY        =   609
      _StockProps     =   78
      BevelWidth      =   1
      Picture         =   "FrmGridCobDocNc.frx":1B5A
   End
   Begin VB.Label LblDV 
      Alignment       =   2  'Center
      BackColor       =   &H000000C0&
      Caption         =   "ATENÇÃO ... CLIENTE COM DOCUMENTO DV E/OU RB"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   300
      Left            =   60
      TabIndex        =   34
      Top             =   5610
      Visible         =   0   'False
      Width           =   6930
   End
   Begin VB.Label LblSerasa 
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
      Height          =   210
      Left            =   7110
      TabIndex        =   26
      Top             =   5700
      Width           =   1635
   End
   Begin VB.Label Label22 
      Alignment       =   2  'Center
      Caption         =   "Consulta ok do Serasa"
      ForeColor       =   &H00800000&
      Height          =   210
      Left            =   7110
      TabIndex        =   25
      Top             =   5520
      Width           =   1635
   End
   Begin VB.Label LblSemCartao 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      Caption         =   "<< sem cartão"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   240
      Left            =   2385
      TabIndex        =   2
      Top             =   6000
      Width           =   1305
   End
   Begin VB.Label LblHistorico 
      Alignment       =   2  'Center
      BackColor       =   &H0000FFFF&
      Caption         =   "COM HISTÓRICO - TODOS OS DOCUMENTOS EMITIDOS"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   300
      Left            =   420
      TabIndex        =   24
      Top             =   3480
      Width           =   11010
   End
   Begin VB.Label LblLiberar 
      Alignment       =   2  'Center
      BackColor       =   &H000000C0&
      Caption         =   "Atenção ... Cliente com 1 documento a ser liberado"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   300
      Left            =   60
      TabIndex        =   23
      Top             =   5370
      Width           =   6930
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      Caption         =   "Cnpj/Cpf:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   240
      Left            =   3885
      TabIndex        =   3
      Top             =   6000
      Width           =   825
   End
   Begin VB.Label LblCartao 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      Caption         =   "Cartão:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   240
      Left            =   150
      TabIndex        =   0
      Top             =   6000
      Width           =   645
   End
End
Attribute VB_Name = "FrmGridCobDocNc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim AA As Integer
'*************************
Dim CpoDes(25) As String
Dim CpoMas(25) As String
Dim CpoPdr(25) As String
Dim CpoTab(25) As String
'*************************
Dim SelCpo As String
Dim SelCol As String
Dim SelMas As String
'*************************
Dim SqlBase As String
Dim SqlFrom As String
Dim SqlSelecionado As String
Dim SqlBasico As String
Dim SqlWhere As String
'*************************
Dim TblCobDoc As Recordset
'*************************
Dim Tipo As String
Dim DocDvRb As Boolean
Private Sub Form_Load()
    ServerOk = "OK"
    LblLiberar.Visible = False
    CmdHistorico.Visible = False
    CmdSHistorico.Visible = True
    LblHistorico = "SEM HISTÓRICO - SOMENTE DOCUMENTOS EM ABERTO OU A SEREM LIBERADOS"
    CmdImprimir.Visible = True
    If EmpresaFixa <> "00" Then
        CmdImprimir.Visible = False
    End If
    Data1.ConnectionString = "Provider=OraOLEDB.Oracle.1;Password=" + SenhaOracle + ";Persist Security Info=True;User ID=" + UsuarioOracle + ";Data Source=" + ServicoOracle
    Data1.CursorLocation = adUseServer
    Tabela
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    If NadaConsta <> "" Then
        TxtCnpjCpf = NadaConsta
        MascTip = "##############": MascCpo = TxtCnpjCpf: Mascara: TxtCnpjCpf = MascRet
        DescricaoCnpjCpf
        TxtCnpjCpf.SetFocus
        Exit Sub
    End If
    '***********************************************
    FraMotivo.Visible = False
    FraMotivo.Left = 850
    FraMotivo.Top = 250
    TxtCartao.SetFocus
    DocDvRb = False
End Sub
Private Sub Form_Unload(Cancel As Integer)
ServerOk = ""
    If FocoPoint = False Then Exit Sub
    FocoPoint = False
    Foco = Transfer
    Foco.SetFocus
End Sub
Private Sub Tabela()
    '**********************************************************
    ' TIPOS
    ' C - CARACTER       C#####-D  PARA DAC
    ' L - LIKE
    ' D - DATA           D##/##/####
    ' N - NUMERO
    '**************************************************************************************************
    '                          [Descrição]        [Mascara]        [Tabela.Campo]       [CampoGrid]
    '**************************************************************************************************
    AA = 0:      CpoPdr(AA) = "[Loja             ][C##            ][CobDoc.Loja        ][Loja          ]"
    AA = AA + 1: CpoPdr(AA) = "[Documento        ][C########      ][CobDoc.Documento   ][Documento     ]"
    AA = AA + 1: CpoPdr(AA) = "[Especie          ][C              ][CobDoc.Especie     ][Especie       ]"
    AA = AA + 1: CpoPdr(AA) = "[Banco            ][C###           ][CobDoc.Banco       ][Banco         ]"
    AA = AA + 1: CpoPdr(AA) = "[Agencia          ][C              ][CobDoc.Agencia     ][Agencia       ]"
    AA = AA + 1: CpoPdr(AA) = "[Emissao          ][D##/##/####    ][CobDoc.Emissao     ][Emissao       ]"
    AA = AA + 1: CpoPdr(AA) = "[Vencimento       ][D##/##/####    ][CobDoc.Vencimento  ][Vencimento    ]"
    AA = AA + 1: CpoPdr(AA) = "[Liberação        ][D##/##/####    ][CobDoc.Liberacao   ][Liberacao     ]"
    AA = AA + 1: CpoPdr(AA) = "[Pagamento        ][D##/##/####    ][CobDoc.Pagamento   ][Pagamento     ]"
    AA = AA + 1: CpoPdr(AA) = "[Valor            ][N              ][CobDoc.Valor       ][Valor         ]"
    AA = AA + 1: CpoPdr(AA) = "[Nome             ][L              ][CadClienteNome.Nome][Nome          ]"
    AA = AA + 1: CpoPdr(AA) = "[Responsavel      ][C#######       ][CobDoc.Responsavel ][Responsavel   ]"
    AA = AA + 1: CpoPdr(AA) = "[Nome Responsavel ][L              ][CadCliente.Nome    ][NomeResp      ]"
    AA = AA + 1: CpoPdr(AA) = "[Cobrador         ][N              ][CobDoc.Cobrador    ][Cobrador      ]"
    AA = AA + 1: CpoPdr(AA) = "[Nome Cobrador    ][L              ][CobCobrador.Nome   ][NomCobr       ]"
    AA = AA + 1: CpoPdr(AA) = "[Ficha            ][C######        ][CobDoc.Ficha       ][Ficha         ]"
    AA = AA + 1: CpoPdr(AA) = "[Alinea           ][C##            ][CobDoc.Alinea      ][Alinea        ]"
    AA = AA + 1: CpoPdr(AA) = "[Registro         ][C##########    ][CobDoc.Registro    ][Registro      ]"
    '**************************************************************************************************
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
        SqlBase = SqlBase + CpoTab(A) + " AS " + CpoGrd
        If AA <> A Then SqlBase = SqlBase + "," + Chr(13) Else SqlBase = SqlBase + " " + Chr(13)
        If InStr(SqlFrom, Tabels) = 0 And A = 0 Then SqlFrom = SqlFrom + Tabels
        If InStr(SqlFrom, Tabels) = 0 And A <> 0 Then SqlFrom = SqlFrom + "," + Chr(13) + Tabels
    Next A
    SqlFrom = Replace(SqlFrom, "CadClienteNome,", "CadCliente,CadCliente CadClienteNome,")
    SqlJoin = Chr(13) + " WHERE " + Chr(13)
    SqlJoin = SqlJoin + " CadClienteNome.Cartao = CobDoc.Cartao" + Chr(13)
    SqlJoin = SqlJoin + " AND " + Chr(13)
    SqlJoin = SqlJoin + " CadCliente.Cartao(+) = CobDoc.Responsavel" + Chr(13)
    SqlJoin = SqlJoin + " AND " + Chr(13)
    SqlJoin = SqlJoin + " NVL(CobCobrador.Codigo ,  CobDoc.Cobrador ) =  CobDoc.Cobrador " + Chr(13)
    If CaminhoCliente = "SAVEG" Then
        If EmpresaFixa <> "00" Then
            SqlJoin = SqlJoin + Chr(13) + " AND " + Chr(13)
            SqlJoin = SqlJoin + " CobDoc.Especie <> " + AspTip + UCase("RC") + AspTip + Chr(13)
        End If
    End If
    If CmdHistorico.Visible = False Then
        SqlJoin = SqlJoin + Chr(13) + " AND " + Chr(13)
        SqlJoin = SqlJoin + " (CobDoc.Liberacao IS NULL " + Chr(13)
        SqlJoin = SqlJoin + Chr(13) + " OR " + Chr(13)
        MascTip = "##/##/####": MascCpo = Format(Date, "DD/MM/YYYY"): Mascara
        SqlJoin = SqlJoin + " CobDoc.Liberacao > " + MascRetSql + ")" + Chr(13)
    End If
    If InStr(UCase(SqlJoin), "WHERE") <> 0 Then
        SqlWhere = "AND" + Chr(13)
    Else
        SqlWhere = "WHERE" + Chr(13)
    End If
    SqlBase = SqlBase + SqlFrom + " " + SqlJoin
    SqlSelecionado = SqlBase
End Sub
Private Sub DBGrid1_Click()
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
    CmdOrdem.ToolTipText = "Classificar por " + SelCol
End Sub
Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 27
    End If
    If KeyAscii = 27 Then
        CmdSair_Click
    End If
    KeyAscii = 0
End Sub
Private Sub CmdHistorico_Click()
    CmdHistorico.Visible = False
    CmdSHistorico.Visible = True
    LblHistorico = "SEM HISTÓRICO - SOMENTE DOCUMENTOS EM ABERTO OU A SEREM LIBERADOS"
    Tabela
    Filtrar
    TxtCnpjCpf.SetFocus
End Sub
Private Sub CmdSHistorico_Click()
    CmdSHistorico.Visible = False
    CmdHistorico.Visible = True
    LblHistorico = "COM HISTÓRICO - TODOS OS DOCUMENTOS EMITIDOS"
    Tabela
    Filtrar
    TxtCnpjCpf.SetFocus
End Sub
Private Sub CmdSair_Click()
    Unload Me
End Sub
Private Sub TxtCartao_GotFocus()
    LblSemCartao.Visible = False
    DocDvRb = False
    LblCartao = "Cartão:"
    TxtCnpjCpf = ""
    TotalAberto = ""
    TotalLimite = ""
    TotalSaldo = ""
    LblNome = ""
    LblEndereco = ""
    LblDados = ""
    LblMotivoDescricao.Caption = ""
    LblMotivoDescricaoObs.Caption = ""
    Data1.Visible = False
    DBGrid1.Visible = False
    CmdOrdem.Visible = False
    MensStatusBar "[F1]-Grid"
    TxtCartao.SelStart = 0
    TxtCartao.SelLength = 7
    TxtCartao.BackColor = &H80000016
    TotalSaldo.BackColor = &H80000005
    TotalSaldo.ForeColor = &H80000012
    LblLiberar.Visible = False
End Sub
Private Sub TxtCartao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCartao = ""
        FocoPoint = True
        Set Foco = Me.TxtCartao
        Transfer = ""
        FrmGridCadCliente.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCartao_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TxtCnpjCpf.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCartao_LostFocus()
    TxtCartao.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCartao) <> 0 Then
        MascTip = "#######": MascCpo = TxtCartao: Mascara: TxtCartao = MascRet
        DescricaoCartao
        If TxtCartao = "" Then Exit Sub
        Filtrar
    End If
End Sub
Private Sub DescricaoCartao()
    SQL = "SELECT CgcCpf, Tipo FROM CadCliente WHERE Cartao = " + MSqlStr(TxtCartao)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        MsgBox UCase("Cartão " + TxtCartao + Chr(13) + Chr(13) + " Não Cadastrado ..."), vbCritical, "Atenção ! ! !"
        TxtCartao = ""
        TxtCartao.SetFocus
        Exit Sub
    Else
        If IsNull(TblCons("Tipo")) Then
            Tipo = "01"
        Else
            Tipo = TblCons("Tipo")
        End If
        TxtCnpjCpf = TblCons("CgcCpf")
    End If
    Set TblCons = Nothing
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        FraMotivo.Visible = False
        TxtCartao.SetFocus
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCnpjCpf_LostFocus()
    If Len(TxtCnpjCpf) > 0 Then
        MsgInvCgcCpf = True
        GetCgcCpf = TxtCnpjCpf
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtCnpjCpf.SetFocus
            Exit Sub
        End If
        MascTip = "##############": MascCpo = TxtCnpjCpf: Mascara: TxtCnpjCpf = MascRet
        DescricaoCnpjCpf
    End If
    TxtCnpjCpf.BackColor = &H80000005
End Sub
Private Sub DescricaoCnpjCpf()
    SQL = "SELECT Cartao, Tipo FROM CadCliente WHERE CgcCpf = " + MSqlStr(TxtCnpjCpf)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        MsgBox "Cnpj/Cpf Não Cadastrado ...", vbCritical, "Atenção ! ! !"
        TxtCnpjCpf.SetFocus
    Else
        If IsNull(TblCons("Tipo")) Then
            Tipo = "01"
        Else
            Tipo = TblCons("Tipo")
        End If
        TxtCartao = TblCons("Cartao")
    End If
    Set TblCons = Nothing
End Sub
Private Sub Filtrar()
    Screen.MousePointer = vbHourglass
    '************************************************
    CmdOrdem.Visible = True
    '************************************************
    CmdOrdem.ToolTipText = "Classificar por " + "CobDoc.Vencimento"
    '************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " CobDoc.Registro AS Registro," + Chr(13)
    SQL = SQL + " CobDocCobr.Ficha AS Ficha" + Chr(13)
    SQL = SQL + " FROM CobDoc,CobDocCobr " + Chr(13)
    SQL = SQL + " WHERE CobDoc.Registro = CobDocCobr.Registro" + Chr(13)
    SQL = SQL + " AND CobDoc.Ficha IS NULL"
    SQL = SQL + " AND (CobDoc.Cartao = " + MSqlStr(TxtCartao)
    SQL = SQL + " OR  "
    SQL = SQL + " CobDoc.Responsavel = " + MSqlStr(TxtCartao) + ") "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
          SQL = "UPDATE CobDoc SET" + Chr(13)
          SQL = SQL + " Ficha = " + MSqlStr(TblCons("Ficha")) + Chr(13)
          SQL = SQL + " WHERE" + Chr(13)
          SQL = SQL + " Registro = " + MSqlStr(TblCons("Registro"))
          AbreTabela.SqlSELECT (SQL)
          TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    '************************************************
    DBGrid1.Visible = True
    SQL = SqlSelecionado
    SQL = SQL + " " + SqlWhere + " "
    SQL = SQL + " (CobDoc.Cartao = " + MSqlStr(TxtCartao)
    SQL = SQL + " OR  "
    SQL = SQL + " CobDoc.Responsavel = " + MSqlStr(TxtCartao) + ") "
    SqlBasico = SQL
    Data1.RecordSource = SQL + " ORDER BY CobDoc.Vencimento"
    Data1.Refresh
   '************************************************
    '                 CLIENTE
    '************************************************
    SQL = "SELECT * FROM CadCliente WHERE Cartao = " + MSqlStr(TxtCartao)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        '   MsgBox "Cartão Não Cadastrado ...", vbCritical, "Atenção ! ! !"
        Screen.MousePointer = 0
        TxtCartao.SetFocus
        Exit Sub
    End If
    If TblCons("CartaoAtivo") = "X" Then
        LblCartao = "Cartão:"
        LblSemCartao.Visible = False
    Else
        LblCartao = "Registro:"
        LblSemCartao.Visible = True
    End If
    LblSerasa = Format(TblCons("Serasa"), "DD/MM/YYYY")
    Cpo = ""
    If Not IsNull(TblCons("Nome")) Then Cpo = Cpo + Trim(TblCons("Nome"))
    If Not IsNull(TblCons("NomeConjuge")) Then Cpo = Cpo + " " + Trim(TblCons("NomeConjuge"))
    SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
    Set TblCep = AbreTabela.SqlSELECT(SQL)
    LblNome.Caption = Cpo
    If Not IsNull(TblCons("Motivo")) Then
        SQL = "SELECT * FROM CobMotivoCC WHERE Codigo = " + AspTip + TblCons("Motivo") + AspTip
        Set TblConsMot = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsMot.EOF) Then
            LblMotivoDescricao.Caption = TblConsMot("Nome") + vbCrLf + MNull(TblConsMot("Observacao"))
            LblMotivoDescricaoObs.Caption = MNull(TblCons("MotivoObs"))
            Set TblConsMot = Nothing
            FraMotivo.Visible = True
        End If
    End If
    If Not (TblCep.EOF) Then
        Cpo = ""
        If Not IsNull(TblCons("Endereco")) Then Cpo = Cpo + Trim((TblCons("Endereco"))) + " "
        If Not IsNull(TblCons("Numero")) Then Cpo = Cpo + Trim((TblCons("Numero"))) + " "
        If Not IsNull(TblCons("Complemento")) Then Cpo = Cpo + Trim((TblCons("Complemento"))) + " "
        Cpo = Cpo + TblCons("Cep")
        If Not IsNull(TblCep("Nome")) Then
            Cpo = Cpo + "-" + Trim(TblCep("Nome")) + " "
        End If
        If Not IsNull(TblCep("Uf")) Then
            Cpo = Cpo + "-" + Trim(TblCep("UF"))
        End If
        LblEndereco.Caption = Cpo
    End If
    Cpo = "Loja:" + Trim(TblCons("Loja")) + "    "
    If Not IsNull(TblCons("Fone")) Then Cpo = Cpo + "Fone :" + Trim((TblCons("Fone"))) + " "
    If Not IsNull(TblCons("FoneComl")) Then Cpo = Cpo + "  Coml :" + Trim((TblCons("FoneComl"))) + " "
    If Not IsNull(TblCons("RG")) Then Cpo = Cpo + "  RG :" + Trim((TblCons("RG"))) + " "
    Cpo = Cpo + "  Nascto:" + Format(TblCons("Nascimento"), "DD/MM/YY")
    LblDados.Caption = Cpo
    '**************************************************************
    '                           SALDO
    '**************************************************************
    SQL = "SELECT Sum(Valor) AS Total FROM CobDoc "
    SQL = SQL + " WHERE "
    SQL = SQL + " (CobDoc.Cartao = " + MSqlStr(TxtCartao)
    SQL = SQL + " OR  "
    SQL = SQL + " CobDoc.Responsavel = " + MSqlStr(TxtCartao) + ") "
    SQL = SQL + " AND Emissao =  Vencimento"
    SQL = SQL + " AND CobDoc.PagamentoFlag = " + MSqlStr("00000000")
    SQL = SQL + " AND Especie IN ('D1','CH','DV','CV','NP')"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblCons("Total")) Then
        ValorVista# = 0
    Else
        ValorVista# = TblCons("Total")
    End If
    Set TblCons = Nothing
    MascTip = "9.999.99#,##": MascCpo = ValorVista#: Mascara: TotalVista.Caption = MascRet
    '**************************************************************
    SQL = "SELECT Sum(Valor) AS Total FROM CobDoc "
    SQL = SQL + " WHERE "
    SQL = SQL + " ((CobDoc.Cartao = " + MSqlStr(TxtCartao)
    SQL = SQL + " OR  "
    SQL = SQL + " CobDoc.Responsavel = " + MSqlStr(TxtCartao) + ") "
    SQL = SQL + " AND CobDoc.PagamentoFlag = " + MSqlStr("00000000") + ") "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblCons("Total")) Then
        ValorPrazo# = 0
    Else
        ValorPrazo# = TblCons("Total")
    End If
    Set TblCons = Nothing
    '**************************************************************
    SQL = "SELECT Limite AS Limite FROM CadClienteTipo WHERE Codigo = " + AspTip + Tipo + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        ValorLimite# = 0
    Else
        If IsNull(TblCons("Limite")) Then
            ValorLimite# = 0
        Else
            ValorLimite# = TblCons("Limite")
        End If
    End If
    Set TblCons = Nothing
    '**************************************************************
    ValorAberto# = ValorVista# + ValorPrazo#
    '**************************************************************
    MascTip = "99.999.99#,##": MascCpo = ValorVista#: Mascara: TotalVista.Caption = MascRet
    MascTip = "99.999.99#,##": MascCpo = ValorPrazo#: Mascara: TotalAberto.Caption = MascRet
    '**************************************************************
    MascTip = "99.999.99#,##": MascCpo = ValorLimite#: Mascara: TotalLimite.Caption = MascRet
    MascTip = "99.999.99#,##": MascCpo = ValorLimite# - ValorPrazo#: Mascara: TotalSaldo.Caption = MascRet
    '**************************************************************
    If ValorLimite# - ValorAberto# >= 0 Then
        TotalSaldo.BackColor = &H80000005
        TotalSaldo.ForeColor = &H80000012
    Else
        TotalSaldo.BackColor = &HC0&
        TotalSaldo.ForeColor = &H80000005
    End If
    '**************************************************************
    SQL = " SELECT Count(*) AS Liberar FROM CobDoc "
    SQL = SQL + " WHERE "
    SQL = SQL + " CobDoc.Cartao = " + MSqlStr(TxtCartao)
    SQL = SQL + " AND "
    MascTip = "##/##/####": MascCpo = Format(Date, "DD/MM/YYYY"): Mascara
    SQL = SQL + " CobDoc.Liberacao > " + MascRetSql
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    QtdLiberar = TblCons("Liberar")
    If QtdLiberar > 0 Then
        LblLiberar.Visible = True
        If QtdLiberar > 1 Then
            LblLiberar = "Atenção ... Cliente com " + CStr(QtdLiberar) + " documentos a serem liberados"
        Else
            LblLiberar = "Atenção ... Cliente com " + CStr(QtdLiberar) + " documento a ser liberado"
        End If
    Else
        LblLiberar.Visible = False
    End If
    Set TblCons = Nothing
    '**************************************************************
    SQL = " SELECT Count(*)  FROM CobDoc "
    SQL = SQL + " WHERE CobDoc.Cartao = " + MSqlStr(TxtCartao)
    SQL = SQL + " AND Especie IN ('DV','RB')"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    QtdRbDv = TblCons(0)
    Set TblCons = Nothing
    If QtdRbDv = 0 Then
       LblDV.Visible = False
       DocDvRb = False
    Else
       LblDV.Visible = True
       DocDvRb = True
    End If
    '**************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Timer1_Timer()
    If DocDvRb = False Then
       LblDV.Visible = False
       Exit Sub
    End If
    LblDV.Visible = True
    If LblDV.BackColor = &HC0& Then LblDV.BackColor = &H8000000F: LblDV.ForeColor = &HC0&: Exit Sub
    If LblDV.BackColor = &H8000000F Then LblDV.BackColor = &HC0&:: LblDV.ForeColor = &H80000005: Exit Sub
End Sub

Private Sub CmdOrdem_GotFocus()
    If SelCpo = "" Then TxtCnpjCpf.SetFocus
End Sub
Private Sub CmdOrdem_Click()
    '************************************************
    If SelCpo = "" Then SelCpo = "CobDoc.Vencimento"
    '************************************************
    Data1.RecordSource = SqlBasico + " ORDER BY " + SelCpo
    Data1.Refresh
    Screen.MousePointer = 0
End Sub
Private Sub CmdImprimir_Click()
    If TxtCartao = "" Then Exit Sub
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    SQL = "DROP TABLE CobDocNC"
    SQLExecutar SQL
    Comando.Execute
    On Error GoTo 0
    '--------------------------------------------
    SQL = "CREATE TABLE CobDocNC "
    SQL = SQL + " AS "
    SQL = SQL + " SELECT * FROM CobDoc "
    SQL = SQL + " WHERE "
    SQL = SQL + " Cartao = " + MSqlStr(TxtCartao)
    'SQL = SQL + " AND CobDoc.PagamentoFlag = " + MSqlStr("00000000")
    AbreTabela.SqlSELECT (SQL)
    '--------------------------------------------
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "CobDocNC.rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = "Posição da Carteira de Cobrança por Cobrador"
    Imprimir.Action = 1
    Screen.MousePointer = 0
End Sub
Private Sub CmdMotivoOk_Click()
    FraMotivo.Visible = False
End Sub
Private Sub CmdClienteOk_Click()
    Me.Hide
    Transfer = TxtCartao + "NADA CONSTA"
    FraMotivo.Visible = False
    FrmCadCliente.Show
End Sub




