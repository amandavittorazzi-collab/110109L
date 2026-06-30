VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form FrmGridCartPosicao 
   Caption         =   "Consulta do Cadastro de Documentos de Devedores"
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
   Icon            =   "FrmGridCartPosicao.frx":0000
   LinkTopic       =   "Form7"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.CheckBox ChkVinculo 
      BackColor       =   &H00C0C000&
      Caption         =   "Analisar Vínculos"
      ForeColor       =   &H80000005&
      Height          =   375
      Left            =   3270
      TabIndex        =   28
      Top             =   5970
      Value           =   1  'Checked
      Width           =   1020
   End
   Begin VB.TextBox TxtCodigo 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H000000C0&
      Height          =   285
      Left            =   3300
      MaxLength       =   7
      TabIndex        =   0
      Top             =   5640
      Width           =   1005
   End
   Begin Threed.SSFrame SSFrame4 
      Height          =   1095
      Left            =   4350
      TabIndex        =   23
      Top             =   5250
      Width           =   2415
      _Version        =   65536
      _ExtentX        =   4260
      _ExtentY        =   1931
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
      Begin VB.TextBox TxtEmiMax 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   250
         Left            =   1500
         MaxLength       =   10
         TabIndex        =   8
         Top             =   810
         Width           =   800
      End
      Begin VB.TextBox TxtEmiMin 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   250
         Left            =   120
         MaxLength       =   10
         TabIndex        =   6
         Top             =   810
         Width           =   800
      End
      Begin Threed.SSCommand CmdSair 
         Height          =   345
         Left            =   1620
         TabIndex        =   4
         ToolTipText     =   "SAIR"
         Top             =   240
         Width           =   705
         _Version        =   65536
         _ExtentX        =   1244
         _ExtentY        =   609
         _StockProps     =   78
         BevelWidth      =   1
         Picture         =   "FrmGridCartPosicao.frx":030A
      End
      Begin Threed.SSCommand CmdHistorico 
         Height          =   345
         Left            =   180
         TabIndex        =   1
         ToolTipText     =   "DOCUMENTOS ABERTO"
         Top             =   240
         Width           =   705
         _Version        =   65536
         _ExtentX        =   1244
         _ExtentY        =   609
         _StockProps     =   78
         BevelWidth      =   1
         Picture         =   "FrmGridCartPosicao.frx":0624
      End
      Begin Threed.SSCommand CmdSHistorico 
         Height          =   345
         Left            =   180
         TabIndex        =   2
         ToolTipText     =   "DOCUMENTOS ABERTO"
         Top             =   240
         Width           =   705
         _Version        =   65536
         _ExtentX        =   1244
         _ExtentY        =   609
         _StockProps     =   78
         BevelWidth      =   1
         Picture         =   "FrmGridCartPosicao.frx":093E
      End
      Begin Threed.SSCommand CmdImprimir 
         Height          =   345
         Left            =   900
         TabIndex        =   3
         ToolTipText     =   "IMPRIMIR"
         Top             =   240
         Width           =   705
         _Version        =   65536
         _ExtentX        =   1244
         _ExtentY        =   609
         _StockProps     =   78
         BevelWidth      =   1
         Picture         =   "FrmGridCartPosicao.frx":0C58
      End
      Begin MSComctlLib.ProgressBar Termometro 
         Height          =   165
         Left            =   180
         TabIndex        =   25
         Top             =   120
         Visible         =   0   'False
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   291
         _Version        =   393216
         Appearance      =   1
         Scrolling       =   1
      End
      Begin VB.Label LblEmiA 
         AutoSize        =   -1  'True
         Caption         =   "A"
         Height          =   210
         Left            =   1140
         TabIndex        =   7
         Top             =   810
         Width           =   120
      End
      Begin VB.Label LblEmi 
         AutoSize        =   -1  'True
         Caption         =   "Emissão para consultar histórico"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   180
         TabIndex        =   5
         Top             =   630
         Width           =   2040
      End
   End
   Begin Threed.SSFrame SSFrame3 
      Height          =   1035
      Left            =   0
      TabIndex        =   16
      Top             =   5310
      Width           =   3300
      _Version        =   65536
      _ExtentX        =   5821
      _ExtentY        =   1826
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
      Begin VB.TextBox TxtJuros 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2500
         MaxLength       =   6
         TabIndex        =   17
         Top             =   510
         Width           =   735
      End
      Begin VB.Label TotalAberto 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H000000C0&
         Height          =   285
         Left            =   735
         TabIndex        =   27
         ToolTipText     =   "Total Aberto para Documentos a Prazo"
         Top             =   100
         Width           =   1695
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Aberto:"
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
         Left            =   45
         TabIndex        =   26
         Top             =   105
         Width           =   645
      End
      Begin VB.Label TotalSaldo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H000000C0&
         Height          =   285
         Left            =   735
         TabIndex        =   22
         Top             =   700
         Width           =   1695
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Saldo:"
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
         Height          =   210
         Left            =   75
         TabIndex        =   21
         Top             =   705
         Width           =   525
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Limite:"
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
         Height          =   210
         Left            =   45
         TabIndex        =   20
         Top             =   405
         Width           =   585
      End
      Begin VB.Label TotalLimite 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00800000&
         Height          =   285
         Left            =   735
         TabIndex        =   19
         Top             =   400
         Width           =   1695
      End
      Begin VB.Label LblNumeroEntr 
         AutoSize        =   -1  'True
         Caption         =   "Juros Mês"
         Height          =   210
         Left            =   2505
         TabIndex        =   18
         Top             =   300
         Width           =   750
      End
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   60
      Top             =   2460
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
      Height          =   735
      Left            =   -90
      TabIndex        =   10
      Top             =   3330
      Width           =   6800
      _Version        =   65536
      _ExtentX        =   11994
      _ExtentY        =   1296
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
         Caption         =   "Dados"
         ForeColor       =   &H000000C0&
         Height          =   195
         Left            =   100
         TabIndex        =   13
         Top             =   500
         Width           =   6450
      End
      Begin VB.Label LblEndereco 
         Alignment       =   2  'Center
         Caption         =   "Endereco"
         ForeColor       =   &H000000C0&
         Height          =   195
         Left            =   100
         TabIndex        =   12
         Top             =   300
         Width           =   6450
      End
      Begin VB.Label LblNome 
         Alignment       =   2  'Center
         Caption         =   "Nome"
         ForeColor       =   &H000000C0&
         Height          =   195
         Left            =   100
         TabIndex        =   11
         Top             =   100
         Width           =   6450
      End
   End
   Begin MSDataGridLib.DataGrid DBGrid1 
      Bindings        =   "FrmGridCartPosicao.frx":0F72
      Height          =   3105
      Left            =   30
      TabIndex        =   9
      Top             =   30
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   5477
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
      ColumnCount     =   22
      BeginProperty Column00 
         DataField       =   "EMPRESA"
         Caption         =   "EE"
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
      BeginProperty Column02 
         DataField       =   "DOCUMENTO"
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
      BeginProperty Column03 
         DataField       =   "COMPLEMENTO"
         Caption         =   "Complemento"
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
      BeginProperty Column05 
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
      BeginProperty Column06 
         DataField       =   "VALOR"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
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
         DataField       =   "VALORPAGO"
         Caption         =   "Valor Pago"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
      EndProperty
      BeginProperty Column09 
         DataField       =   "VALORJUROS"
         Caption         =   "Valor Juros"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
      EndProperty
      BeginProperty Column10 
         DataField       =   "VALORDESCONTOS"
         Caption         =   "Valor Desc"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
      EndProperty
      BeginProperty Column11 
         DataField       =   "APAGAR"
         Caption         =   "A Pagar"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
      EndProperty
      BeginProperty Column12 
         DataField       =   "LOCAL"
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
      BeginProperty Column13 
         DataField       =   "NOMELOCAL"
         Caption         =   "Nome Local"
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
         DataField       =   "ASSOCIADO"
         Caption         =   "Assoc"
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
         DataField       =   "NOMEASSOCIADO"
         Caption         =   "Nome Associado"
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
         DataField       =   "OBSERVACAO"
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
      BeginProperty Column18 
         DataField       =   "VINCULO"
         Caption         =   "Vínculo"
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
      BeginProperty Column19 
         DataField       =   "NOMEVINCULO"
         Caption         =   "Nome Vínculo"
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
      BeginProperty Column20 
         DataField       =   "Devedor"
         Caption         =   "Devedor"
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
      BeginProperty Column21 
         DataField       =   "NomeDevedor"
         Caption         =   "Nome Devedor"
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
            ColumnWidth     =   390,047
         EndProperty
         BeginProperty Column01 
            Alignment       =   2
            ColumnWidth     =   329,953
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column04 
            Alignment       =   2
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column05 
            Alignment       =   2
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column06 
            Alignment       =   1
            ColumnWidth     =   1019,906
         EndProperty
         BeginProperty Column07 
            Alignment       =   2
            ColumnWidth     =   989,858
         EndProperty
         BeginProperty Column08 
            Alignment       =   1
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column09 
            Alignment       =   1
            ColumnWidth     =   854,929
         EndProperty
         BeginProperty Column10 
            Alignment       =   1
            ColumnWidth     =   870,236
         EndProperty
         BeginProperty Column11 
            Alignment       =   1
            ColumnWidth     =   1065,26
         EndProperty
         BeginProperty Column12 
            Alignment       =   2
            ColumnWidth     =   464,882
         EndProperty
         BeginProperty Column13 
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column14 
            Alignment       =   2
            ColumnWidth     =   555,024
         EndProperty
         BeginProperty Column15 
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column16 
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column17 
            Alignment       =   2
            ColumnWidth     =   1049,953
         EndProperty
         BeginProperty Column18 
            Alignment       =   2
            ColumnWidth     =   929,764
         EndProperty
         BeginProperty Column19 
            ColumnWidth     =   2819,906
         EndProperty
         BeginProperty Column20 
            Alignment       =   2
            ColumnWidth     =   975,118
         EndProperty
         BeginProperty Column21 
            ColumnWidth     =   4080,189
         EndProperty
      EndProperty
   End
   Begin Crystal.CrystalReport Imprimir 
      Left            =   6540
      Top             =   3360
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
   Begin MSAdodcLib.Adodc Data2 
      Height          =   330
      Left            =   6810
      Top             =   5970
      Visible         =   0   'False
      Width           =   1335
      _ExtentX        =   2355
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
   Begin MSDataGridLib.DataGrid DbGrid2 
      Bindings        =   "FrmGridCartPosicao.frx":0F86
      Height          =   3225
      Left            =   6750
      TabIndex        =   15
      Top             =   3150
      Width           =   4725
      _ExtentX        =   8334
      _ExtentY        =   5689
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
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "ESPECIE"
         Caption         =   "Especie"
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
         DataField       =   "QUANTIDADE"
         Caption         =   "Quantidade"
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
      BeginProperty Column02 
         DataField       =   "VALOR"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "TIPO"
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            Alignment       =   2
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   645,165
         EndProperty
         BeginProperty Column01 
            Alignment       =   1
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1035,213
         EndProperty
         BeginProperty Column02 
            Alignment       =   1
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1995,024
         EndProperty
         BeginProperty Column03 
            Alignment       =   2
            ColumnWidth     =   404,787
         EndProperty
      EndProperty
   End
   Begin Threed.SSFrame SSFrame2 
      Height          =   1275
      Left            =   0
      TabIndex        =   29
      Top             =   4020
      Width           =   6705
      _Version        =   65536
      _ExtentX        =   11827
      _ExtentY        =   2249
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
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Ult.Compra:"
         Height          =   210
         Left            =   4800
         TabIndex        =   57
         Top             =   690
         Width           =   825
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Cadastro:"
         Height          =   210
         Left            =   60
         TabIndex        =   56
         Top             =   150
         Width           =   705
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Cond.Pgto:"
         Height          =   210
         Left            =   1620
         TabIndex        =   55
         Top             =   150
         Width           =   780
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Maior Atraso Ult.180dd:"
         Height          =   210
         Left            =   60
         TabIndex        =   54
         Top             =   960
         Width           =   1695
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Vr.Médio:"
         Height          =   210
         Left            =   2800
         TabIndex        =   53
         Top             =   690
         Width           =   690
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Maior Prazo:"
         Height          =   210
         Left            =   3030
         TabIndex        =   52
         Top             =   150
         Width           =   900
      End
      Begin VB.Label Label45 
         AutoSize        =   -1  'True
         Caption         =   "Maior Fatura:"
         Height          =   210
         Index           =   0
         Left            =   3500
         TabIndex        =   51
         Top             =   420
         Width           =   945
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Menor Fatura:"
         Height          =   210
         Left            =   60
         TabIndex        =   50
         Top             =   420
         Width           =   1005
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Prox.Vencto:"
         Height          =   210
         Left            =   4800
         TabIndex        =   49
         Top             =   960
         Width           =   945
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "Ult.Vencto:"
         Height          =   210
         Left            =   2800
         TabIndex        =   48
         Top             =   960
         Width           =   795
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "Maior Atraso em  dias :"
         Height          =   210
         Left            =   60
         TabIndex        =   47
         Top             =   690
         Width           =   1665
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Conceito:"
         Height          =   210
         Left            =   4500
         TabIndex        =   46
         Top             =   150
         Width           =   675
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "Ranting:"
         Height          =   210
         Left            =   5760
         TabIndex        =   45
         Top             =   150
         Width           =   585
      End
      Begin VB.Label LblCadastro 
         Alignment       =   2  'Center
         BackColor       =   &H0080FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   270
         Left            =   780
         TabIndex        =   44
         Top             =   150
         Width           =   800
      End
      Begin VB.Label LblCondicao 
         Alignment       =   2  'Center
         BackColor       =   &H0080FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   270
         Left            =   2460
         TabIndex        =   43
         Top             =   150
         Width           =   350
      End
      Begin VB.Label LblMaiorPrazo 
         Alignment       =   2  'Center
         BackColor       =   &H0080FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   270
         Left            =   3960
         TabIndex        =   42
         Top             =   150
         Width           =   500
      End
      Begin VB.Label LblConceito 
         Alignment       =   2  'Center
         BackColor       =   &H0080FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   270
         Left            =   5190
         TabIndex        =   41
         Top             =   150
         Width           =   550
      End
      Begin VB.Label LblRating 
         Alignment       =   2  'Center
         BackColor       =   &H0080FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   270
         Left            =   6420
         TabIndex        =   40
         Top             =   150
         Width           =   250
      End
      Begin VB.Label LblMenorFatDt 
         Alignment       =   2  'Center
         BackColor       =   &H0080FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   270
         Left            =   1095
         TabIndex        =   39
         Top             =   420
         Width           =   850
      End
      Begin VB.Label LblMenorFatVr 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0080FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   270
         Left            =   1960
         TabIndex        =   38
         Top             =   420
         Width           =   1100
      End
      Begin VB.Label LblMaiorFatDt 
         Alignment       =   2  'Center
         BackColor       =   &H0080FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   270
         Left            =   4700
         TabIndex        =   37
         Top             =   420
         Width           =   850
      End
      Begin VB.Label LblMaiorFatVr 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0080FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   270
         Left            =   5560
         TabIndex        =   36
         Top             =   420
         Width           =   1100
      End
      Begin VB.Label LblMaiorAtraso 
         Alignment       =   2  'Center
         BackColor       =   &H0080FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   270
         Left            =   1770
         TabIndex        =   35
         Top             =   690
         Width           =   500
      End
      Begin VB.Label LblValorMedio 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0080FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   270
         Left            =   3600
         TabIndex        =   34
         Top             =   690
         Width           =   1100
      End
      Begin VB.Label LblUltimaCompra 
         Alignment       =   2  'Center
         BackColor       =   &H0080FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   270
         Left            =   5805
         TabIndex        =   33
         Top             =   690
         Width           =   850
      End
      Begin VB.Label LblMaiorAtraso180 
         Alignment       =   2  'Center
         BackColor       =   &H0080FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   270
         Left            =   1770
         TabIndex        =   32
         Top             =   960
         Width           =   500
      End
      Begin VB.Label LblUltVencto 
         Alignment       =   2  'Center
         BackColor       =   &H0080FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   270
         Left            =   3820
         TabIndex        =   31
         Top             =   960
         Width           =   850
      End
      Begin VB.Label LblProxVencto 
         Alignment       =   2  'Center
         BackColor       =   &H0080FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   270
         Left            =   5805
         TabIndex        =   30
         Top             =   960
         Width           =   850
      End
   End
   Begin VB.Label LblCodigo 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C000&
      Caption         =   "CÓDIGO"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   240
      Left            =   3405
      TabIndex        =   24
      Top             =   5370
      Width           =   795
   End
   Begin VB.Label LblHistorico 
      Alignment       =   2  'Center
      BackColor       =   &H0080FFFF&
      Caption         =   "COM HISTÓRICO - TODOS OS DOCUMENTOS EMITIDOS"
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
      Height          =   255
      Left            =   0
      TabIndex        =   14
      Top             =   3120
      Width           =   6690
   End
End
Attribute VB_Name = "FrmGridCartPosicao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim AA As Integer
'********************************************************************************************************************************
Dim CpoDes(25) As String
Dim CpoMas(25) As String
Dim CpoPdr(25) As String
Dim CpoTab(25) As String
'********************************************************************************************************************************
Dim SelCpo As String
Dim SelCol As String
Dim SelMas As String
'********************************************************************************************************************************
Dim SqlBase As String
Dim SqlFrom As String
Dim SqlSelecionado As String
Dim SqlWhere As String
'********************************************************************************************************************************
Dim TblCartDocumentoCons As Recordset
Dim Servico As String
Dim ServicoBanco As String
'********************************************************************************************************************************
Private ToolTip As cTooltip
'********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    On Error Resume Next
    '********************************************* TOOLTIPMULTIPLAS LINHAS ******************************************************
    Dim ToolTipFont As New StdFont
    ToolTipFont.Name = "Courier New"
    ToolTipFont.Size = 8
    Set ToolTip = New cTooltip
    ToolTip.Create Me.hwnd
    ToolTip.MaxWidth = 400       ' In Pixels
    ToolTip.VisibleTime = 10000  ' In Milliseconds, 2000 = 2 seconds
    ToolTip.DelayTime = 500      ' In Milliseconds
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    ToolTip.AddControl TxtCodigo, ""
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Set ToolTip.Font = ToolTipFont
    '****************************************************************************************************************************
    'ToolTip.Destroy - NO FORM UNLOAD
    '****************************************************************************************************************************
    Termometro.Visible = False
    CmdHistorico.Visible = False
    CmdSHistorico.Visible = True
    LblHistorico = "SEM HISTÓRICO - SOMENTE DOCUMENTOS EM ABERTO"
    CmdImprimir.Visible = True
    Servico = ServicoOracle
    ServicoBanco = ""
    '****************************************************************************************************************************
    SQL = "SELECT Juros FROM RecJurosMes" + ServicoBanco + " "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    MascTip = "99#,##": MascCpo = TblCons("Juros"): Mascara: TxtJuros = MascRet
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Data1.ConnectionString = "Provider=OraOLEDB.Oracle.1;Password=" + SenhaOracle + ";Persist Security Info=True;User ID=" + UsuarioOracle + ";Data Source=" + Servico
    Data1.CursorLocation = adUseServer
    '****************************************************************************************************************************
    Data2.ConnectionString = "Provider=OraOLEDB.Oracle.1;Password=" + SenhaOracle + ";Persist Security Info=True;User ID=" + UsuarioOracle + ";Data Source=" + Servico
    Data2.CursorLocation = adUseServer
    Tabela
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show: DoEvents
    TxtEmiMin = Format(TblWorkEmp("Data") - 180, "DD/MM/YYYY")
    TxtEmiMax = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    TxtCodigo.SetFocus
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    ToolTip.Destroy
    If FocoPoint = False Then Exit Sub
    FocoPoint = False
    Foco = Transfer
    Foco.SetFocus
End Sub
Private Sub Tabela()
    '****************************************************************************************************************************
    ' TIPOS
    '********************************************* CCARACTER CD PARA DAC ********************************************************
    ' L - LIKE
    '********************************************* DDATA D// ********************************************************************
    ' N - NUMERO
    '****************************************************************************************************************************
    '                          [Descrição]        [Mascara]        [Tabela.Campo]                      [CampoGrid]
    '****************************************************************************************************************************
    AA = 0:      CpoPdr(AA) = "[Empresa          ][C##            ][CartDocumentoConsTmp.Empresa       ][Empresa       ]"
    AA = AA + 1: CpoPdr(AA) = "[Especie          ][C              ][CartDocumentoConsTmp.Especie       ][Especie       ]"
    AA = AA + 1: CpoPdr(AA) = "[Documento        ][C              ][CartDocumentoConsTmp.Documento     ][Documento     ]"
    AA = AA + 1: CpoPdr(AA) = "[Complemento      ][L              ][CartDocumentoConsTmp.Complemento   ][Complemento   ]"
    AA = AA + 1: CpoPdr(AA) = "[Vinculo          ][C#####-#       ][CartDocumentoConsTmp.Devedor       ][Vinculo       ]"
    AA = AA + 1: CpoPdr(AA) = "[Nome Vinculo     ][L              ][CadVinculo.Nome                    ][NomeVinculo   ]"
    AA = AA + 1: CpoPdr(AA) = "[Devedor          ][C#####-#       ][CartDocumentoConsTmp.Devedor       ][Devedor       ]"
    AA = AA + 1: CpoPdr(AA) = "[Nome Devedor     ][L              ][CadDestinatario.Nome               ][NomeDevedor   ]"
    AA = AA + 1: CpoPdr(AA) = "[Emissao          ][D##/##/####    ][CartDocumentoConsTmp.Emissao       ][Emissao       ]"
    AA = AA + 1: CpoPdr(AA) = "[Vencimento       ][D##/##/####    ][CartDocumentoConsTmp.Vencimento    ][Vencimento    ]"
    AA = AA + 1: CpoPdr(AA) = "[Pagamento        ][D##/##/####    ][CartDocumentoConsTmp.Pagamento     ][Pagamento     ]"
    AA = AA + 1: CpoPdr(AA) = "[Valor            ][N              ][CartDocumentoConsTmp.Valor         ][Valor         ]"
    AA = AA + 1: CpoPdr(AA) = "[ValorPago        ][N              ][CartDocumentoConsTmp.ValorPago     ][ValorPago     ]"
    AA = AA + 1: CpoPdr(AA) = "[ValorJuros       ][N              ][CartDocumentoConsTmp.ValorJuros    ][ValorJuros    ]"
    AA = AA + 1: CpoPdr(AA) = "[ValorDescontos   ][N              ][CartDocumentoConsTmp.ValorDescontos][ValorDescontos]"
    AA = AA + 1: CpoPdr(AA) = "[A Pagar          ][N              ][CartDocumentoConsTmp.APagar        ][APagar        ]"
    AA = AA + 1: CpoPdr(AA) = "[Local            ][C##            ][CartDocumentoConsTmp.Local         ][Local         ]"
    AA = AA + 1: CpoPdr(AA) = "[Nome Local       ][L              ][CadLocCobranca.Nome                ][NomeLocal     ]"
    AA = AA + 1: CpoPdr(AA) = "[Associado        ][C####          ][CartDocumentoConsTmp.Associado     ][Associado     ]"
    AA = AA + 1: CpoPdr(AA) = "[Nome Associado   ][L              ][CadAssociado.Nome                  ][NomeAssociado ]"
    AA = AA + 1: CpoPdr(AA) = "[Observacao       ][L              ][CartDocumentoConsTmp.Observacao    ][Observacao    ]"
    AA = AA + 1: CpoPdr(AA) = "[Registro         ][C##########    ][CartDocumentoConsTmp.Registro      ][Registro      ]"
    '****************************************************************************************************************************
    SqlBase = "SELECT " + Chr(13)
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
    Next A
    SqlFrom = " FROM " + Chr(13)
    SqlFrom = SqlFrom + " CartDocumentoConsTmp" + ServicoBanco + " CartDocumentoConsTmp , " + Chr(13)
    SqlFrom = SqlFrom + " CadDestinatario" + ServicoBanco + "  CadVinculo , " + Chr(13)
    SqlFrom = SqlFrom + " CadDestinatario" + ServicoBanco + "  CadDestinatario , " + Chr(13)
    SqlFrom = SqlFrom + " CadAssociado" + ServicoBanco + " CadAssociado , " + Chr(13)
    SqlFrom = SqlFrom + " CadLocCobranca" + ServicoBanco + " CadLocCobranca  " + Chr(13)
    SqlJoin = " WHERE " + Chr(13)
    SqlJoin = SqlJoin + " CadVinculo.Codigo = CartDocumentoConsTmp.Vinculo " + Chr(13)
    SqlJoin = SqlJoin + " AND " + Chr(13)
    SqlJoin = SqlJoin + " CadDestinatario.Codigo = CartDocumentoConsTmp.Devedor " + Chr(13)
    SqlJoin = SqlJoin + " AND " + Chr(13)
    SqlJoin = SqlJoin + " CadAssociado.CODIGO = CartDocumentoConsTmp.Associado " + Chr(13)
    SqlJoin = SqlJoin + " AND " + Chr(13)
    SqlJoin = SqlJoin + " CadLocCobranca.CODIGO = CartDocumentoConsTmp.Local " + Chr(13)
    If CmdHistorico.Visible = False Then
        SqlJoin = SqlJoin + " AND " + Chr(13)
        SqlJoin = SqlJoin + "CartDocumentoConsTmp.Pagamento IS NULL " + Chr(13)
    End If
    'If InStr(UCase(SqlJoin), "WHERE") <> 0 Then
    '   SqlWHERE = "AND" + Chr(13)
    'Else
    '   SqlWHERE = "WHERE" + Chr(13)
    'End If
    SqlBase = SqlBase + SqlFrom + " " + SqlJoin
    SqlSelecionado = SqlBase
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
    Data1.RecordSource = "SELECT 1 FROM DUAL"
    Data1.Refresh
    Data2.RecordSource = "SELECT 1 FROM DUAL"
    Data2.Refresh
    CmdHistorico.Visible = False
    CmdSHistorico.Visible = True
    LblHistorico = "SEM HISTÓRICO - SOMENTE DOCUMENTOS EM ABERTO"
    Tabela
    Filtrar
End Sub
Private Sub CmdSHistorico_Click()
    Data1.RecordSource = "SELECT 1 FROM DUAL"
    Data1.Refresh
    Data2.RecordSource = "SELECT 1 FROM DUAL"
    Data2.Refresh
    CmdSHistorico.Visible = False
    CmdHistorico.Visible = True
    LblHistorico = "COM HISTÓRICO - TODOS OS DOCUMENTOS EMITIDOS"
    Tabela
    Filtrar
End Sub
Private Sub CmdSair_Click()
    Unload Me
End Sub
Private Sub TxtJuros_GotFocus()
    TxtJuros.SelStart = 0
    TxtJuros.SelLength = Len(TxtJuros)
    TxtJuros.BackColor = &H80000016
End Sub
Private Sub TxtJuros_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtJuros_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        MascTip = "99#.##": MascCpo = TxtJuros: Mascara: TxtJuros = MascRet
        SQL = "UPDATE RecJurosMes SET "
        SQL = SQL + "JUROS = " + MSqlStr(MascRet)
        AbreTabela.SqlSELECT (SQL)
        KeyAscii = 0
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtJuros_LostFocus()
    TxtJuros.BackColor = &H80000005
    If Len(TxtJuros) <> 0 Then
        MascTip = "99#,##": MascCpo = TxtJuros: Mascara: TxtJuros = MascRet
    End If
End Sub
Private Sub TxtCodigo_GotFocus()
    LblCodigo = "Código:"
    LblDevedorDescricao = ""
    TotalLimite = ""
    TotalSaldo = ""
    LblNome = ""
    LblEndereco = ""
    LblDados = ""
    '****************************************************************************************************************************
    LblCadastro = ""
    LblCondicao = ""
    LblMaiorPrazo = ""
    LblConceito = ""
    LblRating = ""
    LblCadastro.Visible = False
    LblCondicao.Visible = False
    LblMaiorPrazo.Visible = False
    LblConceito.Visible = False
    LblRating.Visible = False
    '****************************************************************************************************************************
    LblMenorFatDt = ""
    LblMenorFatVr = ""
    LblMaiorFatDt = ""
    LblMaiorFatVr = ""
    LblMenorFatDt.Visible = False
    LblMenorFatVr.Visible = False
    LblMaiorFatDt.Visible = False
    LblMaiorFatVr.Visible = False
    '****************************************************************************************************************************
    LblMaiorAtraso = ""
    LblValorMedio = ""
    LblUltimaCompra = ""
    LblMaiorAtraso.Visible = False
    LblValorMedio.Visible = False
    LblUltimaCompra.Visible = False
    '****************************************************************************************************************************
    LblMaiorAtraso180 = ""
    LblUltVencto = ""
    LblProxVencto = ""
    LblMaiorAtraso180.Visible = False
    LblUltVencto.Visible = False
    LblProxVencto.Visible = False
    '****************************************************************************************************************************
    Data1.Visible = False
    DBGrid1.Visible = False
    DbGrid2.Visible = False
    MensStatusBar "[F1]-Grid"
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = 7
    TxtCodigo.BackColor = &H80000016
    TotalSaldo.BackColor = &H80000005
    TotalSaldo.ForeColor = &H80000012
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodigo = ""
        FocoPoint = True
        Set Foco = Me.TxtCodigo
        FrmGridCadDestinatario.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        CmdHistorico.Visible = False
        CmdSHistorico.Visible = True
        LblHistorico = "SEM HISTÓRICO - SOMENTE DOCUMENTOS EM ABERTO"
        KeyAscii = 0: SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCodigo_LostFocus()
    TxtCodigo.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCodigo) <> 0 Then
        MascTip = "#####": MascCpo = Left(TxtCodigo, 5): Mascara: TxtCodigo = MascRet
        CalcDac
        DescricaoCodigo
    End If
End Sub
Private Sub DescricaoCodigo()
    Dim Ms As String
    If ChkVinculo.Value = 1 Then
        SQL = "SELECT Vinculo,Nome,Observacao FROM CadDestinatario" + ServicoBanco + " WHERE Codigo = " + MSqlStr(TxtCodigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            Set TblCons = Nothing
            MsgBox "Código Não Cadastrado ...", vbCritical, "Atenção !!!"
            TxtCodigo.SetFocus
            Exit Sub
        End If
        TxtCodigo = TblCons("Vinculo")
        LblDevedorDescricao = TblCons("Nome")
        '************************************************************************************************************************
        If Not (IsNull(TblCons("Observacao"))) Then
            TxtCodigo.FontBold = True
            TxtCodigo.ForeColor = &HC0&
            LblCodigo.BackColor = &HFF&
            Ms = "": MsCol = "": Col = 0
            For A = 1 To Len(TblCons("Observacao"))
                MsCol = MsCol + Mid(TblCons("Observacao"), A, 1)
                Col = Col + 1
                If Col > 30 And Mid(TblCons("Observacao"), A, 1) = " " Then
                    Ms = Ms + Trim(MsCol) + Chr(13): MsCol = "": Col = 0
                End If
                If Mid(TblCons("Observacao"), A, 1) = ":" Or Mid(TblCons("Observacao"), A, 1) = "," Then
                    Ms = Ms + Trim(MsCol) + Chr(13): MsCol = "": Col = 0
                End If
            Next A
            Ms = Ms + Trim(MsCol)
            ToolTip.AddControl TxtCodigo, Ms
        Else
            TxtCodigo.FontBold = False
            TxtCodigo.ForeColor = &H80000012
            LblCodigo.BackColor = &HC000&
        End If
        Set TblCons = Nothing
    End If
    Filtrar
    '****************************************************************************************************************************
End Sub
Private Sub Filtrar()
    LblCadastro.Visible = True
    LblCondicao.Visible = True
    LblMaiorPrazo.Visible = True
    LblConceito.Visible = True
    LblRating.Visible = True
    '****************************************************************************************************************************
    LblMenorFatDt.Visible = True
    LblMenorFatVr.Visible = True
    LblMaiorFatDt.Visible = True
    LblMaiorFatVr.Visible = True
    '****************************************************************************************************************************
    LblMaiorAtraso.Visible = True
    LblValorMedio.Visible = True
    LblUltimaCompra.Visible = True
    '****************************************************************************************************************************
    LblMaiorAtraso180.Visible = True
    LblUltVencto.Visible = True
    LblProxVencto.Visible = True
    '****************************************************************************************************************************
    Termometro.Visible = True
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    SQL = "DROP TABLE CartDocumentoConsTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = "CREATE TABLE CartDocumentoConsTmp "
    SQL = SQL + "AS "
    SQL = SQL + "SELECT * FROM CartDocumentoCons" + ServicoBanco + "  "
    SQL = SQL + "WHERE "
    SQL = SQL + "Empresa = " + AspTip + "XX" + AspTip
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT Count(*) FROM CartDocumento" + ServicoBanco + "  "
    SQL = SQL + "WHERE "
    SQL = SQL + "Devedor IN ("
    If ChkVinculo.Value = 1 Then
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Vinculo = " + MSqlStr(TxtCodigo) + ")"
    Else
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Codigo = " + MSqlStr(TxtCodigo) + ")"
    End If
    If CmdHistorico.Visible = False Then
        SQL = SQL + " AND CartDocumento.Pagamento is null"
    Else
        MascTip = "##/##/####": MascCpo = TxtEmiMin: Mascara: EmiMin = MascRetSql
        MascTip = "##/##/####": MascCpo = TxtEmiMax: Mascara: EmiMax = MascRetSql
        SQL = SQL + " AND "
        SQL = SQL + " Emissao BETWEEN " + EmiMin + " AND " + EmiMax
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Termometro.Min = 0
    Termometro.Max = TblCons(0) + 1
    Termometro.Value = 0
    '****************************************************************************************************************************
    Set TblCons = Nothing
    SQL = "SELECT * FROM CartDocumento "
    SQL = SQL + "WHERE "
    SQL = SQL + "Devedor IN ("
    If ChkVinculo.Value = 1 Then
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Vinculo = " + MSqlStr(TxtCodigo) + ")"
    Else
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Codigo = " + MSqlStr(TxtCodigo) + ")"
    End If
    If CmdHistorico.Visible = False Then
        SQL = SQL + " AND CartDocumento.Pagamento is null"
    Else
        MascTip = "##/##/####": MascCpo = TxtEmiMin: Mascara: EmiMin = MascRetSql
        MascTip = "##/##/####": MascCpo = TxtEmiMax: Mascara: EmiMax = MascRetSql
        SQL = SQL + " AND "
        SQL = SQL + " Emissao BETWEEN " + EmiMin + " AND " + EmiMax
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Termometro.Value = Termometro.Value + 1
            SQL = "INSERT INTO CartDocumentoConsTmp (" + Chr(13)
            SQL = SQL + "Registro ," + Chr(13)
            SQL = SQL + "Empresa ," + Chr(13)
            SQL = SQL + "Especie ," + Chr(13)
            SQL = SQL + "Documento ," + Chr(13)
            SQL = SQL + "Complemento ," + Chr(13)
            SQL = SQL + "Vinculo ," + Chr(13)
            SQL = SQL + "Devedor ," + Chr(13)
            SQL = SQL + "Emissao ," + Chr(13)
            SQL = SQL + "Vencimento ," + Chr(13)
            SQL = SQL + "Pagamento ," + Chr(13)
            SQL = SQL + "Valor ," + Chr(13)
            SQL = SQL + "ValorPago ," + Chr(13)
            SQL = SQL + "ValorJuros ," + Chr(13)
            SQL = SQL + "ValorDescontos ," + Chr(13)
            SQL = SQL + "Local ," + Chr(13)
            SQL = SQL + "Associado ," + Chr(13)
            SQL = SQL + "Observacao )" + Chr(13)
            SQL = SQL + "VALUES (" + Chr(13)
            SQL = SQL + AspTip + "0000" + TblCons("Registro") + AspTip + " ," + Chr(13)
            SQL = SQL + MSqlStr(TblCons("Empresa")) + "  ," + Chr(13)
            SQL = SQL + MSqlStr(TblCons("Especie")) + "  ," + Chr(13)
            SQL = SQL + AspTip + TblCons("Documento") + AspTip + "  ," + Chr(13)
            If Not (IsNull(TblCons("Parcial"))) Then
                SQL = SQL + AspTip + "Parcial:" + TblCons("Parcial") + AspTip + "  ," + Chr(13)
            Else
                SQL = SQL + "'00'" + ", " + Chr(13)
            End If
            SQL = SQL + MSqlStr(TxtCodigo) + " ," + Chr(13)
            SQL = SQL + MSqlStr(TblCons("Devedor")) + " ," + Chr(13)
            MascTip = "##/##/####": MascCpo = TblCons("Emissao"): Mascara
            SQL = SQL + MascRetSql + ", " + Chr(13)
            MascTip = "##/##/####": MascCpo = TblCons("Vencimento"): Mascara
            SQL = SQL + MascRetSql + ", " + Chr(13)
            If Not (IsNull(TblCons("Pagamento"))) Then
                MascTip = "##/##/####": MascCpo = TblCons("Pagamento"): Mascara
                SQL = SQL + MascRetSql + ", " + Chr(13)
            Else
                SQL = SQL + "NULL " + ", " + Chr(13)
            End If
            MascTip = "9999999#.##": MascCpo = TblCons("Valor"): Mascara
            SQL = SQL + MSqlStr(MascRet) + " ," + Chr(13)
            If Not (IsNull(TblCons("ValorPago"))) Then
                MascTip = "9999999#.##": MascCpo = TblCons("ValorPago"): Mascara
            Else
                MascTip = "9999999#.##": MascCpo = 0: Mascara
            End If
            SQL = SQL + MSqlStr(MascRet) + " ," + Chr(13)
            MascTip = "9999999#.##": MascCpo = MVal(TblCons("ValorJuros")): Mascara
            SQL = SQL + MSqlStr(MascRet) + " ," + Chr(13)
            MascTip = "9999999#.##": MascCpo = TblCons("ValorDescontos"): Mascara
            SQL = SQL + MSqlStr(MascRet) + " ," + Chr(13)
            SQL = SQL + AspTip + TblCons("Local") + AspTip + " ," + Chr(13)
            SQL = SQL + AspTip + TblCons("Associado") + AspTip + " ," + Chr(13)
            If Not (IsNull(TblCons("Observacao"))) Then
                SQL = SQL + AspTip + Left(TblCons("Observacao"), 50) + AspTip + " )"
            Else
                SQL = SQL + "NULL " + ") "
            End If
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Termometro.Visible = False
    '****************************************************************************************************************************
    MascTip = "999.9#": MascCpo = TxtJuros: Mascara: Juros = MascRet
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara: Base = MascRetSql
    '****************************************************************************************************************************
    SQL = "UPDATE CartDocumentoConsTmp SET"
    SQL = SQL + " APagar = Valor + (Valor / 30 / 100) * " + AspTip + Juros + AspTip + " * (" + Base + "- Vencimento)"
    SQL = SQL + " WHERE "
    SQL = SQL + " Pagamento IS NULL "
    SQL = SQL + " AND "
    SQL = SQL + " Vencimento < " + Base
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE CartDocumentoConsTmp SET"
    SQL = SQL + " APagar = " + MSqlStr("0")
    SQL = SQL + " WHERE "
    SQL = SQL + " Pagamento IS NOT NULL "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE CartDocumentoConsTmp SET"
    SQL = SQL + " APagar = Valor "
    SQL = SQL + " WHERE "
    SQL = SQL + " Pagamento IS NOT NULL "
    SQL = SQL + " AND "
    SQL = SQL + " Vencimento < " + Base
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DBGrid1.Visible = True
    SQL = SqlSelecionado
    SQL = SQL + " " + SqlWhere + " " + SelCpo + " "
    Data1.RecordSource = SQL + " ORDER BY CartDocumentoConsTmp.Vencimento"
    Data1.Refresh
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DROP TABLE CartDocumentoConsTmpEsp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = "CREATE TABLE CartDocumentoConsTmpEsp "
    SQL = SQL + "AS "
    SQL = SQL + "SELECT 'AB' AS Tipo , Especie, Count(*) AS Quantidade ,Sum(Valor) AS Valor  FROM CartDocumentoConsTmp" + ServicoBanco + "  WHERE Pagamento IS NULL GROUP BY Especie "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO CartDocumentoConsTmpEsp "
    SQL = SQL + "SELECT 'BX',Especie,Count(*) AS Quantidade ,Sum(Valor) AS Valor  FROM CartDocumentoConsTmp" + ServicoBanco + "  WHERE Pagamento IS NOT NULL GROUP BY Especie "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO CartDocumentoConsTmpEsp "
    SQL = SQL + "SELECT 'TT',Especie ,Count(*) AS Quantidade ,Sum(Valor) AS Valor  FROM CartDocumentoConsTmp" + ServicoBanco + "   GROUP BY Especie"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO CartDocumentoConsTmpEsp "
    SQL = SQL + "SELECT 'AB','TT',Count(*) AS Quantidade ,Sum(Valor) AS Valor  FROM CartDocumentoConsTmp" + ServicoBanco + "  WHERE Pagamento IS NULL "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO CartDocumentoConsTmpEsp "
    SQL = SQL + "SELECT 'BX','TT',Count(*) AS Quantidade ,Sum(Valor) AS Valor  FROM CartDocumentoConsTmp" + ServicoBanco + "  WHERE Pagamento IS NOT NULL "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DbGrid2.Visible = True
    SQL = "SELECT Especie, Quantidade , Valor , Tipo  FROM CartDocumentoConsTmpEsp" + ServicoBanco + "  ORDER BY Especie, Tipo "
    Data2.RecordSource = SQL
    Data2.Refresh
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    '                 Devedor
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadDestinatario" + ServicoBanco + "  WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        Screen.MousePointer = 0
        TxtCodigo.SetFocus
        Exit Sub
    End If
    Cpo = ""
    If Not IsNull(TblCons("NomeFat")) Then Cpo = Cpo + " " + Trim(TblCons("NomeFat"))
    SQL = "SELECT * FROM Cep" + ServicoBanco + "  WHERE Codigo = " + AspTip + TblCons("Cep") + AspTip
    Set TblCep = AbreTabela.SqlSELECT(SQL)
    LblNome.Caption = Cpo
    If Not (TblCep.EOF) Then
        Cpo = ""
        If Not IsNull(TblCons("Endereco")) Then Cpo = Cpo + Trim((TblCons("Endereco"))) + " "
        If Not IsNull(TblCons("Numero")) Then Cpo = Cpo + Trim((TblCons("Numero"))) + " "
        If Not IsNull(TblCons("Bairro")) Then Cpo = Cpo + Trim((TblCons("Bairro"))) + " "
        Cpo = Cpo + TblCons("Cep")
        If Not IsNull(TblCep("Nome")) Then
            Cpo = Cpo + "-" + Trim(TblCep("Nome")) + " "
        End If
        If Not IsNull(TblCep("Uf")) Then
            Cpo = Cpo + "-" + Trim(TblCep("UF"))
        End If
        LblEndereco.Caption = Cpo
    End If
    Cpo = ""
    If Not IsNull(TblCons("Fone1")) Then Cpo = Cpo + "Fones:" + Trim((TblCons("Fone1"))) + " "
    If Not IsNull(TblCons("Fone2")) Then Cpo = Cpo + " " + Trim((TblCons("Fone2"))) + " "
    If Not IsNull(TblCons("IeRg")) Then Cpo = Cpo + " IE:" + Trim((TblCons("IeRg"))) + " "
    If Not IsNull(TblCons("CnpjCpf")) Then Cpo = Cpo + " Cnpj:" + Trim((TblCons("CnpjCpf"))) + " "
    LblDados.Caption = Cpo
    '****************************************************************************************************************************
    LblCadastro = CStr(Format(TblCons("Cadastro"), "DD/MM/YY"))
    '****************************************************************************************************************************
    LblCondicao = TblCons("Condicao1")
    '****************************************************************************************************************************
    SQL = "SELECT Max(Vencimento - Emissao + 1) AS Resultado FROM CartDocumento" + ServicoBanco + "  "
    SQL = SQL + "WHERE "
    SQL = SQL + "Devedor IN ("
    If ChkVinculo.Value = 1 Then
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Vinculo = " + MSqlStr(TxtCodigo) + ")"
    Else
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Codigo = " + MSqlStr(TxtCodigo) + ")"
    End If
    Set TblConsDados = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsDados.EOF) Then
        If Not (IsNull(TblConsDados("Resultado"))) Then LblMaiorPrazo = TblConsDados("Resultado")
    End If
    Set TblConsDados = Nothing
    '****************************************************************************************************************************
    If Not (IsNull(TblCons("Rating"))) Then LblRating = TblCons("Rating")
    '****************************************************************************************************************************
    LblConceito = MNull(TblCons("Conceito"))
    '****************************************************************************************************************************
    SQL = "SELECT Min(Valor) AS Resultado FROM CartDocumento" + ServicoBanco + "  "
    SQL = SQL + "WHERE "
    SQL = SQL + "Devedor IN ("
    If ChkVinculo.Value = 1 Then
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Vinculo = " + MSqlStr(TxtCodigo) + ")"
    Else
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Codigo = " + MSqlStr(TxtCodigo) + ")"
    End If
    Set TblConsDados = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsDados.EOF) Then
        If Not (IsNull(TblConsDados("Resultado"))) Then
            MascTip = "9999999#.##": MascCpo = TblConsDados("Resultado"): Mascara
            LblMenorFatVr = MascRet
        End If
    End If
    Set TblConsDados = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Min(Emissao) AS Resultado FROM CartDocumento" + ServicoBanco + "  "
    SQL = SQL + "WHERE "
    SQL = SQL + "Devedor IN ("
    If ChkVinculo.Value = 1 Then
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Vinculo = " + MSqlStr(TxtCodigo) + ")"
    Else
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Codigo = " + MSqlStr(TxtCodigo) + ")"
    End If
    SQL = SQL + " AND "
    SQL = SQL + "Valor = " + AspTip + LblMenorFatVr + AspTip
    Set TblConsDados = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsDados.EOF) Then
        If Not (IsNull(TblConsDados("Resultado"))) Then
            LblMenorFatDt = CStr(Format(TblConsDados("Resultado"), "DD/MM/YY"))
        End If
    End If
    Set TblConsDados = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT Max(Valor) AS Resultado FROM CartDocumento" + ServicoBanco + "  "
    SQL = SQL + "WHERE "
    SQL = SQL + "Devedor IN ("
    If ChkVinculo.Value = 1 Then
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Vinculo = " + MSqlStr(TxtCodigo) + ")"
    Else
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Codigo = " + MSqlStr(TxtCodigo) + ")"
    End If
    Set TblConsDados = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsDados.EOF) Then
        If Not (IsNull(TblConsDados("Resultado"))) Then
            MascTip = "9999999#.##": MascCpo = TblConsDados("Resultado"): Mascara
            LblMaiorFatVr = MascRet
        End If
    End If
    Set TblConsDados = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Max(Emissao) AS Resultado FROM CartDocumento" + ServicoBanco + "  "
    SQL = SQL + "WHERE "
    SQL = SQL + "Devedor IN ("
    If ChkVinculo.Value = 1 Then
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Vinculo = " + MSqlStr(TxtCodigo) + ")"
    Else
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Codigo = " + MSqlStr(TxtCodigo) + ")"
    End If
    SQL = SQL + " AND "
    SQL = SQL + "Valor = " + AspTip + LblMaiorFatVr + AspTip
    Set TblConsDados = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsDados.EOF) Then
        If Not (IsNull(TblConsDados("Resultado"))) Then
            LblMaiorFatDt = CStr(Format(TblConsDados("Resultado"), "DD/MM/YY"))
        End If
    End If
    Set TblConsDados = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT Max(Pagamento - Vencimento) AS Resultado FROM CartDocumento" + ServicoBanco + "  "
    SQL = SQL + "WHERE "
    SQL = SQL + "Devedor IN ("
    If ChkVinculo.Value = 1 Then
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Vinculo = " + MSqlStr(TxtCodigo) + ")"
    Else
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Codigo = " + MSqlStr(TxtCodigo) + ")"
    End If
    Set TblConsDados = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsDados.EOF) Then
        If Not (IsNull(TblConsDados("Resultado"))) Then
            LblMaiorAtraso = TblConsDados("Resultado")
        End If
    End If
    Set TblConsDados = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Count(*) AS Resultado FROM CartDocumento" + ServicoBanco + " "
    SQL = SQL + "WHERE "
    SQL = SQL + "Devedor IN ("
    If ChkVinculo.Value = 1 Then
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Vinculo = " + MSqlStr(TxtCodigo) + ")"
    Else
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Codigo = " + MSqlStr(TxtCodigo) + ")"
    End If
    Set TblConsDados = AbreTabela.SqlSELECT(SQL)
    If TblConsDados("Resultado") <> 0 Then
        Qtd = TblConsDados("Resultado")
        Set TblConsDados = Nothing
        SQL = "SELECT Sum(Valor) AS Resultado FROM CartDocumento" + ServicoBanco + "  "
        SQL = SQL + "WHERE "
        SQL = SQL + "Devedor IN ("
        If ChkVinculo.Value = 1 Then
            SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Vinculo = " + MSqlStr(TxtCodigo) + ")"
        Else
            SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Codigo = " + MSqlStr(TxtCodigo) + ")"
        End If
        Set TblConsDados = AbreTabela.SqlSELECT(SQL)
        If Not (IsNull(TblConsDados("Resultado"))) Then
            MascTip = "9999999#.##": MascCpo = TblConsDados("Resultado") / Qtd: Mascara
            LblValorMedio = MascRet
        End If
    End If
    Set TblConsDados = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Max(Emissao) AS Resultado FROM CartDocumento" + ServicoBanco + "  "
    SQL = SQL + "WHERE "
    SQL = SQL + "Devedor IN ("
    If ChkVinculo.Value = 1 Then
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Vinculo = " + MSqlStr(TxtCodigo) + ")"
    Else
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Codigo = " + MSqlStr(TxtCodigo) + ")"
    End If
    Set TblConsDados = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsDados.EOF) Then
        If Not (IsNull(TblConsDados("Resultado"))) Then
            LblUltimaCompra = CStr(Format(TblConsDados("Resultado"), "DD/MM/YY"))
        End If
    End If
    Set TblConsDados = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT Max(Pagamento - Vencimento) AS Resultado FROM CartDocumento" + ServicoBanco + "  "
    SQL = SQL + "WHERE "
    SQL = SQL + "Devedor IN ("
    If ChkVinculo.Value = 1 Then
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Vinculo = " + MSqlStr(TxtCodigo) + ")"
    Else
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Codigo = " + MSqlStr(TxtCodigo) + ")"
    End If
    SQL = SQL + " AND "
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data") - 180: Mascara
    SQL = SQL + "Emissao > =" + MascRetSql
    Set TblConsDados = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsDados.EOF) Then
        If Not (IsNull(TblConsDados("Resultado"))) Then
            LblMaiorAtraso180 = TblConsDados("Resultado")
        End If
    End If
    Set TblConsDados = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Max(Vencimento) AS Resultado FROM CartDocumento" + ServicoBanco + "  "
    SQL = SQL + "WHERE "
    SQL = SQL + "Devedor IN ("
    If ChkVinculo.Value = 1 Then
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Vinculo = " + MSqlStr(TxtCodigo) + ")"
    Else
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Codigo = " + MSqlStr(TxtCodigo) + ")"
    End If
    Set TblConsDados = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsDados.EOF) Then
        If Not (IsNull(TblConsDados("Resultado"))) Then
            LblUltVencto = CStr(Format(TblConsDados("Resultado"), "DD/MM/YY"))
        End If
    End If
    Set TblConsDados = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Min(Vencimento) AS Resultado FROM CartDocumento" + ServicoBanco + "  "
    SQL = SQL + "WHERE "
    SQL = SQL + "Devedor IN ("
    If ChkVinculo.Value = 1 Then
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Vinculo = " + MSqlStr(TxtCodigo) + ")"
    Else
        SQL = SQL + "SELECT Codigo FROM CadDestinatario" + ServicoBanco + "  WHERE Codigo = " + MSqlStr(TxtCodigo) + ")"
    End If
    SQL = SQL + " AND "
    SQL = SQL + "Pagamento IS NULL"
    Set TblConsDados = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsDados.EOF) Then
        If Not (IsNull(TblConsDados("Resultado"))) Then
            LblProxVencto = CStr(Format(TblConsDados("Resultado"), "DD/MM/YY"))
        End If
    End If
    Set TblConsDados = Nothing
    '****************************************************************************************************************************
    If TblCons.EOF Then
        ValorLimite# = 0
    Else
        If IsNull(TblCons("Credito")) Then
            ValorLimite# = 0
        Else
            ValorLimite# = TblCons("Credito")
        End If
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '                  SALDO
    '****************************************************************************************************************************
    SQL = "SELECT Sum(Valor) AS Total FROM CartDocumentoConsTmp" + ServicoBanco + "  "
    SQL = SQL + " WHERE "
    SQL = SQL + " (CartDocumentoConsTmp.Vinculo = " + MSqlStr(TxtCodigo)
    SQL = SQL + " OR  "
    SQL = SQL + " CartDocumentoConsTmp.Devedor = " + MSqlStr(TxtCodigo) + ") "
    SQL = SQL + "  AND Emissao <> Vencimento"
    SQL = SQL + "  AND CartDocumentoConsTmp.Pagamento is null"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblCons("Total")) Then
        ValorAberto# = 0
    Else
        ValorAberto# = TblCons("Total")
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    MascTip = "99.999.99#,##": MascCpo = ValorAberto#: Mascara: TotalAberto.Caption = MascRet
    MascTip = "99.999.99#,##": MascCpo = ValorLimite#: Mascara: TotalLimite.Caption = MascRet
    MascTip = "99.999.99#,##": MascCpo = ValorLimite# - ValorAberto#: Mascara: TotalSaldo.Caption = MascRet
    '****************************************************************************************************************************
    If ValorLimite# - ValorAberto# >= 0 Then
        TotalSaldo.BackColor = &H80000005
        TotalSaldo.ForeColor = &H80000012
    Else
        TotalSaldo.BackColor = &HC0&
        TotalSaldo.ForeColor = &H80000005
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdImprimir_Click()
    If TxtCodigo = "" Then Exit Sub
    Screen.MousePointer = vbHourglass
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "CartDocumentoCons.rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = "Posição da Carteira de Cobrança de Devedors"
    Imprimir.Action = 1
    Screen.MousePointer = 0
End Sub
Private Sub CalcDac()
    If Val(TxtCodigo) = 0 Then TxtCodigo = "": Exit Sub
    Calcular = 0: WZA = Left(TxtCodigo, 5)
    For AA = 1 To Len(WZA)
        Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
    Next AA
    DACR = Calcular - Int(Calcular / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
    TxtCodigo = Left(TxtCodigo, 5) + "-" + Right(Str(Calcular), 1)
End Sub
Private Sub TxtEmiMin_GotFocus()
    If Val(TxtEmiMin) = 0 Then
        TxtEmiMin = Format(Date, "DD/MM/YYYY")
    End If
    TxtEmiMin.SelStart = 0
    TxtEmiMin.SelLength = Len(TxtEmiMin)
End Sub
Private Sub TxtEmiMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmiMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtEmiMin_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtEmiMin: Mascara: TxtEmiMin = MascRet
End Sub
Private Sub TxtEmiMax_GotFocus()
    If Val(TxtEmiMax) = 0 Then
        TxtEmiMax = Format(Date, "DD/MM/YYYY")
    End If
    TxtEmiMax.SelStart = 0
    TxtEmiMax.SelLength = Len(TxtEmiMax)
End Sub
Private Sub TxtEmiMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmiMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtEmiMax_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtEmiMax: Mascara: TxtEmiMax = MascRet
End Sub
