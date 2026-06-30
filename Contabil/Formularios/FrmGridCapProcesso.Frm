VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form FrmGridCapProcesso 
   Caption         =   "Consulta de Processos do Contas a Pagar"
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
   Icon            =   "FrmGridCapProcesso.frx":0000
   LinkTopic       =   "Form7"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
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
      Left            =   5480
      TabIndex        =   4
      Text            =   "a"
      Top             =   5950
      Width           =   210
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
      Left            =   6450
      TabIndex        =   2
      Top             =   5600
      Width           =   3390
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
      TabIndex        =   0
      Text            =   "Codigo :"
      Top             =   5610
      Width           =   3915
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
      Left            =   5690
      TabIndex        =   1
      Text            =   "Parte:"
      Top             =   5600
      Width           =   690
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
      Left            =   5690
      TabIndex        =   5
      Top             =   5950
      Width           =   4155
   End
   Begin MSDataGridLib.DataGrid DBGrid1 
      Bindings        =   "FrmGridCapProcesso.frx":030A
      Height          =   4995
      Left            =   60
      TabIndex        =   11
      Top             =   120
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   8811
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
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   29
      BeginProperty Column00 
         DataField       =   "PROCESSO"
         Caption         =   "Processo"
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
         DataField       =   "Empresa"
         Caption         =   "Empresa"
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
         DataField       =   "ORIGEM"
         Caption         =   "Origem"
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
         DataField       =   "FORNECEDOR"
         Caption         =   "Fornec"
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
         DataField       =   "NOMEFORN"
         Caption         =   "Nome Fornecedor"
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
            Format          =   "dd/MM/yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column06 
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
      BeginProperty Column07 
         DataField       =   "GEMREGISTRO"
         Caption         =   "Gems "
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
      BeginProperty Column09 
         DataField       =   "ENTRADA"
         Caption         =   "Entrada"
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
      BeginProperty Column10 
         DataField       =   "VENCIMENTO"
         Caption         =   "Vencimento"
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
      BeginProperty Column11 
         DataField       =   "PROGRAMACAO"
         Caption         =   "Programação"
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
      BeginProperty Column12 
         DataField       =   "CF"
         Caption         =   "CF"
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
         DataField       =   "NOMECF"
         Caption         =   "Nome da Conta Financeira"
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
         DataField       =   "VLRDOCUMENTO"
         Caption         =   "Vlr.Documento"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   2
         EndProperty
      EndProperty
      BeginProperty Column15 
         DataField       =   "VLRPROCESSO"
         Caption         =   "Vlr.Processo"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   2
         EndProperty
      EndProperty
      BeginProperty Column16 
         DataField       =   "PAGAMENTODATA"
         Caption         =   "Pagamento"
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
      BeginProperty Column17 
         DataField       =   "PAGAMENTOBANCO"
         Caption         =   "Bco.Pgto"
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
         DataField       =   "PAGAMENTOVALOR"
         Caption         =   "Vlr.Pago"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   2
         EndProperty
      EndProperty
      BeginProperty Column19 
         DataField       =   "PREDATADO"
         Caption         =   "Pré Datado"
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
      BeginProperty Column20 
         DataField       =   "TIPOENTRADA"
         Caption         =   "Tp.Entr"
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
         DataField       =   "TIPOPAGAMENTO"
         Caption         =   "Tp.Pgto"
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
      BeginProperty Column22 
         DataField       =   "OKBOLETO"
         Caption         =   "Bol"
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
      BeginProperty Column23 
         DataField       =   "OKDESCONTO"
         Caption         =   "Des"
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
      BeginProperty Column24 
         DataField       =   "OKCONTABIL"
         Caption         =   "Cont"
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
      BeginProperty Column25 
         DataField       =   "OKMARCADO"
         Caption         =   "Pap"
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
         DataField       =   "OKEFETIVADO"
         Caption         =   "Efet"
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
         DataField       =   "OKFINANCEIRO"
         Caption         =   "Fin"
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
      BeginProperty Column28 
         DataField       =   "GEMREGISTRO"
         Caption         =   "Reg.Gems"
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
            ColumnWidth     =   764,787
         EndProperty
         BeginProperty Column01 
            Alignment       =   2
            ColumnWidth     =   705,26
         EndProperty
         BeginProperty Column02 
            Alignment       =   2
            ColumnWidth     =   599,811
         EndProperty
         BeginProperty Column03 
            Alignment       =   2
            ColumnWidth     =   599,811
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   2264,882
         EndProperty
         BeginProperty Column05 
            Alignment       =   2
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   929,764
         EndProperty
         BeginProperty Column07 
            Alignment       =   2
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column08 
            Alignment       =   2
            ColumnWidth     =   374,74
         EndProperty
         BeginProperty Column09 
            Alignment       =   2
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column10 
            Alignment       =   2
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column11 
            Alignment       =   2
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column12 
            Alignment       =   2
            ColumnWidth     =   569,764
         EndProperty
         BeginProperty Column13 
            ColumnWidth     =   2129,953
         EndProperty
         BeginProperty Column14 
            Alignment       =   1
            ColumnWidth     =   1094,74
         EndProperty
         BeginProperty Column15 
            Alignment       =   1
            ColumnWidth     =   1094,74
         EndProperty
         BeginProperty Column16 
            Alignment       =   2
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column17 
            Alignment       =   2
            ColumnWidth     =   764,787
         EndProperty
         BeginProperty Column18 
            Alignment       =   1
            ColumnWidth     =   1094,74
         EndProperty
         BeginProperty Column19 
            Alignment       =   2
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column20 
            Alignment       =   2
            ColumnWidth     =   629,858
         EndProperty
         BeginProperty Column21 
            Alignment       =   2
            ColumnWidth     =   689,953
         EndProperty
         BeginProperty Column22 
            Alignment       =   2
            ColumnWidth     =   299,906
         EndProperty
         BeginProperty Column23 
            Alignment       =   2
            ColumnWidth     =   299,906
         EndProperty
         BeginProperty Column24 
            Alignment       =   2
            ColumnWidth     =   299,906
         EndProperty
         BeginProperty Column25 
            Alignment       =   2
            ColumnWidth     =   299,906
         EndProperty
         BeginProperty Column26 
            Alignment       =   2
            ColumnWidth     =   299,906
         EndProperty
         BeginProperty Column27 
            Alignment       =   2
            ColumnWidth     =   299,906
         EndProperty
         BeginProperty Column28 
            Alignment       =   2
            ColumnWidth     =   810,142
         EndProperty
      EndProperty
   End
   Begin Threed.SSCommand CmdSair 
      Height          =   820
      Left            =   10550
      TabIndex        =   10
      ToolTipText     =   "FECHAR E SAIR"
      Top             =   5520
      Width           =   910
      _Version        =   65536
      _ExtentX        =   1605
      _ExtentY        =   1446
      _StockProps     =   78
      Caption         =   "Sair"
      BevelWidth      =   1
      Picture         =   "FrmGridCapProcesso.frx":031E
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
      TabIndex        =   3
      Top             =   5950
      Width           =   3870
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   840
      Left            =   950
      Top             =   5520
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
      Height          =   820
      Left            =   20
      TabIndex        =   6
      ToolTipText     =   "SELECIONAR"
      Top             =   5520
      Width           =   910
      _Version        =   65536
      _ExtentX        =   1605
      _ExtentY        =   1446
      _StockProps     =   78
      Caption         =   "Filtrar"
      BevelWidth      =   1
      Picture         =   "FrmGridCapProcesso.frx":0638
   End
   Begin Threed.SSCommand CmdOrdem 
      Height          =   530
      Left            =   20
      TabIndex        =   7
      ToolTipText     =   "CRESCENTE"
      Top             =   5520
      Width           =   450
      _Version        =   65536
      _ExtentX        =   794
      _ExtentY        =   935
      _StockProps     =   78
      BevelWidth      =   1
      Picture         =   "FrmGridCapProcesso.frx":0BD2
   End
   Begin Threed.SSCommand CmdOrdemDes 
      Height          =   530
      Left            =   470
      TabIndex        =   8
      ToolTipText     =   "DECRESCENTE"
      Top             =   5520
      Width           =   450
      _Version        =   65536
      _ExtentX        =   794
      _ExtentY        =   935
      _StockProps     =   78
      BevelWidth      =   1
      Picture         =   "FrmGridCapProcesso.frx":116C
   End
   Begin Threed.SSOption OptGeral 
      Height          =   315
      Left            =   9450
      TabIndex        =   12
      Top             =   5190
      Width           =   975
      _Version        =   65536
      _ExtentX        =   1720
      _ExtentY        =   564
      _StockProps     =   78
      Caption         =   "Geral"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSOption OptAberto 
      Height          =   315
      Left            =   1230
      TabIndex        =   13
      Top             =   5130
      Width           =   1605
      _Version        =   65536
      _ExtentX        =   2831
      _ExtentY        =   556
      _StockProps     =   78
      Caption         =   "Aberto"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Value           =   -1  'True
   End
   Begin Threed.SSOption OptPago 
      Height          =   315
      Left            =   5130
      TabIndex        =   14
      Top             =   5160
      Width           =   1275
      _Version        =   65536
      _ExtentX        =   2249
      _ExtentY        =   564
      _StockProps     =   78
      Caption         =   "Pago"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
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
      Left            =   20
      TabIndex        =   9
      Top             =   6060
      Width           =   910
   End
End
Attribute VB_Name = "FrmGridCapProcesso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CpoDes(30) As String
Dim CpoMas(30) As String
Dim CpoPdr(30) As String
Dim CpoTab(30) As String
'*********************************************************************************************************************************
Dim SelCpo As String
Dim SelCol As String
Dim SelMas As String
'*********************************************************************************************************************************
Dim SqlBase As String
Dim SqlFrom As String
Dim SqlSelecionado As String
Dim SqlWhere As String
Dim SqlVisao As String
'*********************************************************************************************************************************
Dim TblCapProcesso As Recordset
'*********************************************************************************************************************************

Private Sub Form_Load()
    ServerOk = "OK"
    Data1.ConnectionString = "Provider=OraOLEDB.Oracle.1;Password=" + SenhaOracle + ";Persist Security Info=True;User ID=" + UsuarioOracle + ";Data Source=" + ServicoOracle
    Data1.CursorLocation = adUseServer
    Tabela
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    DoEvents
    LblOpcao = "Data"
    CmdFiltrar.Visible = True
    CmdOrdem.Visible = False
    CmdOrdemDes.Visible = False
    LblOrdem.Visible = False
    TxtParte = ""
    DispGrid
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    On Error Resume Next
    If FocoPoint = False Then Exit Sub
    FocoPoint = False
    Foco = Transfer
    Foco.SetFocus
End Sub
Private Sub ChkMultiEmpresa_Click()
    Tabela
    CmdFiltrar.Visible = True
    CmdOrdem.Visible = False
    CmdOrdemDes.Visible = False
    LblOrdem.Visible = False
    StartGrid
    TxtInicial.SetFocus
End Sub
Private Sub Tabela()
    '****************************************************************************************************************************
    'TIPOS
    '****************************************************************************************************************************
    '********************************************* CCARACTER CD PARA DAC ********************************************************
    '****************************************************************************************************************************
    'L - LIKE
    '****************************************************************************************************************************
    '********************************************* DDATAD// *********************************************************************
    '****************************************************************************************************************************
    'N - NUMERO
    '****************************************************************************************************************************
    '[Descrição]      [Mascara]        [Tabela.Campo]       [CampoGrid]
    '****************************************************************************************************************************
    AA = 0:      CpoPdr(AA) = "[Processo       ][C######-##     ][CapProcesso.Processo        ][Processo        ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa        ][C##            ][CapProcesso.Empresa         ][Empresa         ]"
    AA = AA + 1: CpoPdr(AA) = "[Origem         ][C##            ][CapProcesso.Origem          ][Origem          ]"
    AA = AA + 1: CpoPdr(AA) = "[Fornecedor     ][C#####-D       ][CapProcesso.Fornecedor      ][Fornecedor      ]"
    AA = AA + 1: CpoPdr(AA) = "[Fornecedor Nome][L              ][CadFornecedor.Razao         ][NomeForn        ]"
    AA = AA + 1: CpoPdr(AA) = "[Emissao        ][D##/##/####    ][CapProcesso.Emissao         ][Emissao         ]"
    AA = AA + 1: CpoPdr(AA) = "[Documento      ][L              ][CapProcesso.Documento       ][Documento       ]"
    AA = AA + 1: CpoPdr(AA) = "[Gems           ][C########      ][CapProcesso.GemRegistro     ][GemRegistro     ]"
    AA = AA + 1: CpoPdr(AA) = "[Banco          ][C###           ][CapProcesso.Banco           ][Banco           ]"
    AA = AA + 1: CpoPdr(AA) = "[Entrada        ][D##/##/####    ][CapProcesso.Entrada         ][Entrada         ]"
    AA = AA + 1: CpoPdr(AA) = "[Vencimento     ][D##/##/####    ][CapProcesso.Vencimento      ][Vencimento      ]"
    AA = AA + 1: CpoPdr(AA) = "[ProgramaCao    ][D##/##/####    ][CapProcesso.ProgramaCao     ][ProgramaCao     ]"
    AA = AA + 1: CpoPdr(AA) = "[Cf             ][C#######       ][CapProcesso.Cf              ][Cf              ]"
    AA = AA + 1: CpoPdr(AA) = "[Cf Nome        ][L              ][CadBancoCF.Nome             ][NomEcf          ]"
    AA = AA + 1: CpoPdr(AA) = "[Vlr Documento  ][N              ][CapProcesso.VlrDocumento    ][VlrDocumento    ]"
    AA = AA + 1: CpoPdr(AA) = "[Vlr Processo   ][N              ][CapProcesso.VlrProcesso     ][VlrProcesso     ]"
    AA = AA + 1: CpoPdr(AA) = "[Pagamento Data ][D##/##/####    ][CapProcesso.PagamentoData   ][PagamentoData   ]"
    AA = AA + 1: CpoPdr(AA) = "[Pagamento Banco][C###           ][CapProcesso.PagamentoBanco  ][PagamentoBanco  ]"
    AA = AA + 1: CpoPdr(AA) = "[Pagamento Valor][N              ][CapProcesso.PagamentoValor  ][PagamentoValor  ]"
    AA = AA + 1: CpoPdr(AA) = "[PreDataDo      ][D##/##/####    ][CapProcesso.PreDataDo       ][PreDataDo       ]"
    AA = AA + 1: CpoPdr(AA) = "[TipoEntrada    ][C###           ][CapProcesso.TipoEntrada     ][TipoEntrada     ]"
    AA = AA + 1: CpoPdr(AA) = "[TipoPagamento  ][C###           ][CapProcesso.TipoPagamento   ][TipoPagamento   ]"
    AA = AA + 1: CpoPdr(AA) = "[OkBoleto       ][C              ][CapProcesso.OkBoleto        ][OkBoleto        ]"
    AA = AA + 1: CpoPdr(AA) = "[OkDesconto     ][C              ][CapProcesso.OkDesconto      ][OkDesconto      ]"
    AA = AA + 1: CpoPdr(AA) = "[OkContabil     ][C              ][CapProcesso.OkContabil      ][OkContabil      ]"
    AA = AA + 1: CpoPdr(AA) = "[OkMarCadO      ][C              ][CapProcesso.OkMarCadO       ][OkMarCadO       ]"
    AA = AA + 1: CpoPdr(AA) = "[OkEfetIvaDo    ][C              ][CapProcesso.OkEfetIvaDo     ][OkEfetIvaDo     ]"
    AA = AA + 1: CpoPdr(AA) = "[OkFinanceiro   ][C              ][CapProcesso.OkFinanceiro    ][OkFinanceiro    ]"
    AA = AA + 1: CpoPdr(AA) = "[GemRegistro    ][C########      ][CapProcesso.GemRegistro     ][GemRegistro     ]"
    '****************************************************************************************************************************
    SqlBase = "SELECT "
    SqlFrom = Chr(13) + "FROM "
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
        SqlBase = SqlBase + " " + Mid(CpoTab(A), InStr(CpoTab(A), " ") + 1) + " AS " + CpoGrd
        If AA <> A Then SqlBase = SqlBase + "," + Chr(13) Else SqlBase = SqlBase + " "
        If InStr(SqlFrom, Tabels) = 0 And A = 0 Then SqlFrom = SqlFrom + Tabels
        If InStr(SqlFrom, Tabels) = 0 And A <> 0 Then SqlFrom = SqlFrom + ", " + Tabels
    Next A
    SqlJoin = Chr(13) + "WHERE CadFornecedor.Codigo = CapProcesso.Fornecedor "
    SqlJoin = SqlJoin + Chr(13) + "AND CadBancoCf.Codigo = CapProcesso.CF "
    SqlJoin = SqlJoin + Chr(13) + "AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    If InStr(UCase(SqlJoin), "WHERE") <> 0 Then
        SqlWhere = "AND"
    Else
        SqlWhere = "WHERE"
    End If
    SqlBase = SqlBase + " " + SqlFrom + " " + SqlJoin
    SqlVisao = SqlFrom + " " + SqlJoin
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
    SQL = "SELECT Min(" + Mid(SelCpo, InStr(SelCpo, " ") + 1) + ") AS " + Mid(SelCpo, InStr(SelCpo, ".") + 1) + SqlVisao + Chr(13)
    If OptAberto.Value = True Then
        SQL = SQL + " AND CapProcesso.PagamentoFlag = " + MSqlStr("00000000")
    End If
    If OptPago.Value = True Then
        SQL = SQL + " AND CapProcesso.PagamentoFlag <> " + MSqlStr("00000000")
    End If
    Set TblCapProcesso = AbreTabela.SqlSELECT(SQL)
    TxtInicial = Trim(TblCapProcesso(Mid(SelCpo, InStr(SelCpo, ".") + 1)))
    Set TblCapProcesso = Nothing
    If Left(SelMas, 1) = "D" Then MascMsg = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
    '****************************************************************************************************************************
    SQL = "SELECT Max(" + Mid(SelCpo, InStr(SelCpo, " ") + 1) + ") AS " + Mid(SelCpo, InStr(SelCpo, ".") + 1) + SqlVisao + Chr(13)
    If OptAberto.Value = True Then
        SQL = SQL + " AND CapProcesso.PagamentoFlag = " + MSqlStr("00000000")
    End If
    If OptPago.Value = True Then
        SQL = SQL + " AND CapProcesso.PagamentoFlag <> " + MSqlStr("00000000")
    End If
    Set TblCapProcesso = AbreTabela.SqlSELECT(SQL)
    TxtFinal = Trim(TblCapProcesso(Mid(SelCpo, InStr(SelCpo, ".") + 1)))
    Set TblCapProcesso = Nothing
    If Left(SelMas, 1) = "D" Then MascMsg = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtFinal: Mascara: TxtFinal = MascRet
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
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        CmdFiltrar.SetFocus
        Exit Sub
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
    If Left(SelMas, 1) = "D" Then MascMsg = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
    TxtInicial.SelStart = 0
    TxtInicial.SelLength = Len(TxtInicial)
End Sub
Private Sub TxtInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtInicial_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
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
        MascMsg = "Nao": MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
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
    If Left(SelMas, 1) = "D" Then MascMsg = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtFinal: Mascara: TxtFinal = MascRet
    TxtFinal.SelStart = 0
    TxtFinal.SelLength = Len(TxtFinal)
End Sub
Private Sub TxtFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFinal_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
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
        MascMsg = "Nao": MascCpo = TxtFinal: Mascara: TxtFinal = MascRet
        If Right(SelMas, 2) = "-D" Then
            CodDac = TxtFinal: CalcDac: TxtFinal = CodDac
        End If
    End If
    If (Left(SelMas, 1) <> "D" And TxtFinal < TxtInicial) Then
        MsgBox UCase(SelCol + " inicial Maior que " + SelCol + " final"), vbInformation, "Atenção ..."
        TxtInicial.SetFocus
    End If
    If Left(SelMas, 1) = "D" Then
        If MVal(TxtFinal) <> 0 Or MVal(TxtInicial) <> 0 Then
           TxtInicial.SetFocus
           Exit Sub
        End If
        If CDate(TxtFinal) < CDate(TxtInicial) Then
            MsgBox UCase(SelCol + " inicial Maior que " + SelCol + " final"), vbExclamation, "Atenção ! ! !"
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
    On Error Resume Next: DataGrid.ToolTipText = "TRANSFERIR  [Enter ou Esc]    FILTRO DINÂMICO [Marcar e Clique Duplo]"
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        CmdFiltrar_Click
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
            SQL = SQL + SelCpo + " >= " + MSqlStr(TxtInicial) + " AND " + SelCpo + " <= " + MSqlStr(TxtFinal)
        End If
        GoTo 100
    End If
    If Left(SelMas, 1) = "D" Then
        MascMsg = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtInicial: Mascara
        If MascRetSql = "" Then GoTo 100
        MascRetSqlInicial = MascRetSql
        MascMsg = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtFinal: Mascara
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
    SQL = SQL + " " + SqlWhere + " " + SelCpo + " >= " + MSqlStr(TxtInicial) + " AND " + SelCpo + " <= " + MSqlStr(TxtFinal)
100
    If OptAberto.Value = True Then
       SQL = SQL + " AND CapProcesso.PagamentoFlag = " + MSqlStr("00000000")
    End If
    If OptPago.Value = True Then
       SQL = SQL + " AND CapProcesso.PagamentoFlag <> " + MSqlStr("00000000")
    End If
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
    If DBGrid1.Col < 0 Then Exit Sub
    Screen.MousePointer = vbHourglass
    SQL = SqlSelecionado
    Cpo = MSqlStr(DBGrid1.Columns(DBGrid1.Col))
    SelMas = CpoMas(DBGrid1.Col)
    If Left(SelMas, 1) = "N" Then
        MascTip = "99999999999999#.##########": MascCpo = DBGrid1.Columns(DBGrid1.Col): Mascara
        Cpo = Trim(MascRet)
    End If
    If Left(SelMas, 1) = "D" Then
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = DBGrid1.Columns(DBGrid1.Col): Mascara
        Cpo = MascRetSql
    End If
    SQL = SQL + " AND " + SelCpo + " = " + Cpo + Chr(13)
    If OptAberto.Value = True Then
        SQL = SQL + " AND CapProcesso.PagamentoFlag = " + MSqlStr("00000000") + Chr(13)
    End If
    If OptPago.Value = True Then
        SQL = SQL + " AND CapProcesso.PagamentoFlag <> " + MSqlStr("00000000") + Chr(13)
    End If
    SqlSelecionado = SQL
    Data1.RecordSource = SQL + " ORDER BY " + SelCpo
    Data1.Refresh
    Screen.MousePointer = 0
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
Private Sub DBGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    DispGrid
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
    Transfer = DBGrid1.Columns(0)
    Open "C:\Linner\DBGrid1.Txt" For Output As #1
    Print #1, DBGrid1.SelEndCol
    Close #1
    Unload Me
End Sub
Private Sub CmdSair_Click()
    Unload Me
End Sub
Private Sub StartGrid()
    If TxtInicial = "" And TxtFinal = "" Then
        DispGrid
    End If
    SqlSelecionado = SqlBase
End Sub
Private Sub MCalcDac()
    Calcular = 0: WZA = Left(CodDac, 5)
    For AA = 1 To Len(WZA)
        Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
    Next AA
    DACR = Calcular - Int(Calcular / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
    CodDac = Left(CodDac, 5) + "-" + Right(Str$(Calcular), 1)
End Sub
Private Sub OptAberto_Click(Value As Integer)
    Data1.RecordSource = "SELECT * FROM Capprocesso WHERE Processo = '0'"
    Data1.Refresh
    CmdFiltrar.Visible = True
    CmdOrdem.Visible = False
    CmdOrdemDes.Visible = False
    LblOrdem.Visible = False
    StartGrid
    DispGrid
    TxtInicial.SetFocus
End Sub
Private Sub OptPago_Click(Value As Integer)
    Data1.RecordSource = "SELECT * FROM Capprocesso WHERE Processo = '0'"
    Data1.Refresh
    CmdFiltrar.Visible = True
    CmdOrdem.Visible = False
    CmdOrdemDes.Visible = False
    LblOrdem.Visible = False
    StartGrid
    DispGrid
    TxtInicial.SetFocus
End Sub
Private Sub OptGeral_Click(Value As Integer)
    Data1.RecordSource = "SELECT * FROM Capprocesso WHERE Processo = '0'"
    Data1.Refresh
    CmdFiltrar.Visible = True
    CmdOrdem.Visible = False
    CmdOrdemDes.Visible = False
    LblOrdem.Visible = False
    StartGrid
    DispGrid
    TxtInicial.SetFocus
End Sub
