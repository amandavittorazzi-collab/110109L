VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form FrmGridEstAnalitico 
   Caption         =   "Consulta Analititica de Estoques"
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
   Icon            =   "FrmGridEstAnalitico.frx":0000
   LinkTopic       =   "Form7"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin Threed.SSCommand CmdReSize 
      Height          =   255
      Left            =   90
      TabIndex        =   25
      Tag             =   "NoResize"
      ToolTipText     =   "Formulário com Tecnologia Linner ReSizer"
      Top             =   60
      Width           =   255
      _Version        =   65536
      _ExtentX        =   441
      _ExtentY        =   441
      _StockProps     =   78
      BevelWidth      =   1
      Picture         =   "FrmGridEstAnalitico.frx":08CA
   End
   Begin VB.CheckBox ChkAjustado 
      Caption         =   "Ajustado Custo"
      ForeColor       =   &H00008000&
      Height          =   210
      Left            =   2790
      TabIndex        =   9
      Top             =   5160
      Width           =   1515
   End
   Begin VB.OptionButton OptFisFin 
      Caption         =   "On Line"
      ForeColor       =   &H00008000&
      Height          =   210
      Index           =   2
      Left            =   4530
      TabIndex        =   11
      Top             =   5330
      Width           =   1100
   End
   Begin VB.ComboBox TxtEmpresa 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1200
      Sorted          =   -1  'True
      TabIndex        =   4
      Text            =   "Combo1"
      Top             =   5350
      Width           =   645
   End
   Begin VB.OptionButton OptFisFin 
      Caption         =   "Financeiro"
      ForeColor       =   &H00800080&
      Height          =   210
      Index           =   1
      Left            =   4530
      TabIndex        =   12
      Top             =   5520
      Width           =   1100
   End
   Begin VB.OptionButton OptFisFin 
      Caption         =   "Físico"
      ForeColor       =   &H00C00000&
      Height          =   210
      Index           =   0
      Left            =   4530
      TabIndex        =   10
      Top             =   5130
      Value           =   -1  'True
      Width           =   1100
   End
   Begin VB.ListBox ListaResumo 
      BackColor       =   &H00E3FDFB&
      BeginProperty Font 
         Name            =   "Lucida Console"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1056
      Left            =   5610
      TabIndex        =   22
      Top             =   5250
      Width           =   5350
   End
   Begin VB.TextBox TxtDtMin 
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
      Left            =   1920
      MaxLength       =   10
      TabIndex        =   6
      Top             =   5350
      Width           =   1150
   End
   Begin VB.TextBox TxtDtMax 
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
      Left            =   3240
      MaxLength       =   10
      TabIndex        =   8
      Top             =   5350
      Width           =   1150
   End
   Begin VB.TextBox TxtProduto 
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
      Height          =   315
      Left            =   80
      MaxLength       =   8
      TabIndex        =   2
      Top             =   5350
      Width           =   1000
   End
   Begin Threed.SSCommand CmdSair 
      Height          =   600
      Left            =   10980
      TabIndex        =   24
      ToolTipText     =   "FECHAR E SAIR"
      Top             =   5790
      Width           =   495
      _Version        =   65536
      _ExtentX        =   873
      _ExtentY        =   1058
      _StockProps     =   78
      BevelWidth      =   1
      Picture         =   "FrmGridEstAnalitico.frx":11A4
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   10080
      Top             =   4470
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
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
   Begin MSDataGridLib.DataGrid DBGrid1 
      Bindings        =   "FrmGridEstAnalitico.frx":14BE
      Height          =   5115
      Left            =   60
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   9022
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      HeadLines       =   1
      RowHeight       =   11
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   6.75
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
      ColumnCount     =   18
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
         DataField       =   "DATA"
         Caption         =   "DATA"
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
      BeginProperty Column02 
         DataField       =   "INICIAL"
         Caption         =   "INICIAL"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "0,000"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "INICIALCM"
         Caption         =   "INICIALCM"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0,0000"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   "INICIALTOTAL"
         Caption         =   "INICIALTOTAL"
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
         DataField       =   "QUANTIDADE"
         Caption         =   "QUANTIDADE"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "0,000"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   "UNITARIO"
         Caption         =   "UNITARIO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0,0000"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   "IPI"
         Caption         =   "IPI"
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
      BeginProperty Column08 
         DataField       =   "ICMS"
         Caption         =   "ICMS"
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
      BeginProperty Column09 
         DataField       =   "PISCOFINS"
         Caption         =   "PIS/COFINS"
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
         DataField       =   "SEGFRETE"
         Caption         =   "DESP-DESC"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0,0000"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
      EndProperty
      BeginProperty Column11 
         DataField       =   "CUSTO"
         Caption         =   "CUSTO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0,0000"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
      EndProperty
      BeginProperty Column12 
         DataField       =   "CUSTOTOTAL"
         Caption         =   "CUSTOTOTAL"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0,0000"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
      EndProperty
      BeginProperty Column13 
         DataField       =   "FINAL"
         Caption         =   "FINAL"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "0,000"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column14 
         DataField       =   "FINALCM"
         Caption         =   "FINALCM"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0,0000"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
      EndProperty
      BeginProperty Column15 
         DataField       =   "FINALTOTAL"
         Caption         =   "FINALTOTAL"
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
      BeginProperty Column16 
         DataField       =   "TIPO"
         Caption         =   "TIPO"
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
         DataField       =   "GEMS"
         Caption         =   "GEMS"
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
         AllowRowSizing  =   0   'False
         AllowSizing     =   0   'False
         BeginProperty Column00 
            Alignment       =   2
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   255,118
         EndProperty
         BeginProperty Column01 
            Alignment       =   2
            ColumnWidth     =   585,071
         EndProperty
         BeginProperty Column02 
            Alignment       =   1
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column03 
            Alignment       =   1
            ColumnWidth     =   824,882
         EndProperty
         BeginProperty Column04 
            Alignment       =   1
            ColumnWidth     =   989,858
         EndProperty
         BeginProperty Column05 
            Alignment       =   1
            ColumnWidth     =   989,858
         EndProperty
         BeginProperty Column06 
            Alignment       =   1
            ColumnWidth     =   734,74
         EndProperty
         BeginProperty Column07 
            Alignment       =   1
            ColumnWidth     =   854,929
         EndProperty
         BeginProperty Column08 
            Alignment       =   1
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column09 
            Alignment       =   1
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column10 
            Alignment       =   1
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column11 
            Alignment       =   1
            ColumnWidth     =   750,047
         EndProperty
         BeginProperty Column12 
            Alignment       =   1
            ColumnWidth     =   959,811
         EndProperty
         BeginProperty Column13 
            Alignment       =   1
            ColumnWidth     =   734,74
         EndProperty
         BeginProperty Column14 
            Alignment       =   1
            ColumnWidth     =   689,953
         EndProperty
         BeginProperty Column15 
            Alignment       =   1
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column16 
            Alignment       =   2
            ColumnWidth     =   945,071
         EndProperty
         BeginProperty Column17 
            Alignment       =   2
            ColumnWidth     =   689,953
         EndProperty
      EndProperty
   End
   Begin Threed.SSCommand CmdImprimir 
      Height          =   600
      Left            =   10995
      TabIndex        =   23
      ToolTipText     =   "Gerar Arquivo Texto"
      Top             =   5130
      Width           =   495
      _Version        =   65536
      _ExtentX        =   873
      _ExtentY        =   1058
      _StockProps     =   78
      BevelWidth      =   1
      Picture         =   "FrmGridEstAnalitico.frx":14D2
   End
   Begin Threed.SSCommand CmdX2 
      Height          =   255
      Left            =   5220
      TabIndex        =   19
      ToolTipText     =   "Aumentar a Fonte do Grid"
      Top             =   5730
      Width           =   315
      _Version        =   65536
      _ExtentX        =   556
      _ExtentY        =   441
      _StockProps     =   78
      Caption         =   "*2"
      ForeColor       =   8388736
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   0
   End
   Begin Threed.SSCommand CmdD2 
      Height          =   255
      Left            =   5220
      TabIndex        =   20
      ToolTipText     =   "Diminuir a Fonte do Grid"
      Top             =   6060
      Width           =   315
      _Version        =   65536
      _ExtentX        =   556
      _ExtentY        =   441
      _StockProps     =   78
      Caption         =   "/2"
      ForeColor       =   8421376
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   0
   End
   Begin VB.Label LblConversorUnidade 
      Alignment       =   2  'Center
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   177
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   285
      Left            =   4710
      TabIndex        =   18
      Top             =   6060
      Width           =   405
   End
   Begin VB.Label LblConversorFator 
      Alignment       =   2  'Center
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   177
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   285
      Left            =   3060
      TabIndex        =   17
      Top             =   6060
      Width           =   1605
   End
   Begin VB.Label LblCompraFator 
      Alignment       =   2  'Center
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   177
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   285
      Left            =   960
      TabIndex        =   15
      Top             =   6060
      Width           =   1603
   End
   Begin VB.Label LblUnConversor 
      Alignment       =   2  'Center
      BackColor       =   &H000000C0&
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
      ForeColor       =   &H80000005&
      Height          =   285
      Left            =   2655
      TabIndex        =   16
      Top             =   6060
      Width           =   375
   End
   Begin VB.Label LblConversor 
      AutoSize        =   -1  'True
      Caption         =   "Con&versor:"
      Height          =   210
      Left            =   120
      TabIndex        =   14
      Top             =   6060
      Width           =   810
   End
   Begin VB.Label LblProdutoDescricao 
      Alignment       =   2  'Center
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   177
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   285
      Left            =   75
      TabIndex        =   13
      Top             =   5730
      Width           =   5055
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "&Empresa :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   180
      Left            =   1200
      TabIndex        =   3
      Top             =   5160
      Width           =   645
   End
   Begin VB.Label LblListaResumo 
      BackColor       =   &H8000000D&
      Caption         =   " DESCRIÇÃO       QUANT.       MÉDIO      TOTAL"
      BeginProperty Font 
         Name            =   "Lucida Console"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   195
      Left            =   5610
      TabIndex        =   21
      Top             =   5100
      Width           =   5355
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      Caption         =   "Periodo :"
      ForeColor       =   &H000000C0&
      Height          =   210
      Left            =   1950
      TabIndex        =   5
      Top             =   5160
      Width           =   630
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      Caption         =   "à"
      ForeColor       =   &H000000C0&
      Height          =   210
      Left            =   3120
      TabIndex        =   7
      Top             =   5350
      Width           =   90
   End
   Begin VB.Label LblProduto 
      AutoSize        =   -1  'True
      Caption         =   "&Produto :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   180
      Left            =   80
      TabIndex        =   1
      Top             =   5160
      Width           =   570
   End
End
Attribute VB_Name = "FrmGridEstAnalitico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim AA As Integer
'*********************************************************************************************************************************
Dim CpoDes(25) As String
Dim CpoMas(25) As String
Dim CpoPdr(25) As String
Dim CpoTab(25) As String
'*********************************************************************************************************************************
Dim SelCpo As String
Dim SelCol As String
Dim SelMas As String
'*********************************************************************************************************************************
Dim SqlBase As String
Dim SqlFrom As String
Dim SqlSelecionado As String
Dim SqlSelecionadoTxt As String
Dim SqlWhere As String
'*********************************************************************************************************************************
Dim TblEstMovimentoView As Recordset
'*********************************************************************************************************************************
Dim SqlDataGeral As String

Private Sub Form_Load()
    ServerOk = "OK"
    Data1.ConnectionString = "Provider=OraOLEDB.Oracle.1;Password=" + SenhaOracle + ";Persist Security Info=True;User ID=" + UsuarioOracle + ";Data Source=" + ServicoOracle
    Data1.CursorLocation = adUseServer
    Tabela
    ReSizePosition Me
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    TxtDtMin = Format(CDate(TblWorkEmp("Data") - 89), "DD/MM/YYYY")
    TxtDtMax = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    '****************************************************************************************************************************
    TxtEmpresa.Clear
    SQL = "SELECT Codigo FROM CadEmpresa "
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then SQL = SQL + " WHERE Codigo <= " + AspTip + "50" + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        TxtEmpresa.AddItem (TblCons("Codigo"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    TxtEmpresa = TblWorkEmp("Empresa")
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
        If TblWorkEmp("Empresa") > "50" Then
            TxtEmpresa = MFormat(TblWorkEmp("Empresa") - 50, "##")
        End If
    End If
    LblFantasia = TblWorkEmp("Fantasia")
    '****************************************************************************************************************************
    If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
        OptFisFin(2).Visible = False
    End If
    '****************************************************************************************************************************
    DBGrid1.Columns(3).Visible = FalseOptFisFin
    DBGrid1.Columns(4).Visible = False
    DBGrid1.Columns(6).Visible = False
    DBGrid1.Columns(7).Visible = False
    DBGrid1.Columns(8).Visible = False
    DBGrid1.Columns(9).Visible = False
    DBGrid1.Columns(10).Visible = False
    DBGrid1.Columns(11).Visible = False
    DBGrid1.Columns(12).Visible = False
    DBGrid1.Columns(14).Visible = False
    DBGrid1.Columns(15).Visible = False
    TxtProduto.SetFocus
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
    If UsuarioCodigo = "" Then
        SQL = "SELECT UsuarioCodigo FROM (" + Chr(13)
        SQL = SQL + " SELECT ROWNUM AS UsuarioCodigo,Usuario" + Chr(13)
        SQL = SQL + " FROM MnuUsuario" + Chr(13)
        SQL = SQL + " ORDER BY ROWID" + Chr(13)
        SQL = SQL + "                 )" + Chr(13)
        SQL = SQL + "WHERE " + Chr(13)
        SQL = SQL + "Usuario = " + MSqlStr(UsuarioOracle)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        UsuarioCodigo = MFormat(TblCons("UsuarioCodigo"), "###")
        Set TblCons = Nothing
    End If
    '************************************************************************************************************************
    V_EstMovimento = CaminhoOracle + ".V" + UsuarioCodigo + "_EstMovimento"
    '************************************************************************************************************************
       '[Descrição]         [Mascara]        [Tabela.Campo]                 [CampoGrid]
    '****************************************************************************************************************************
    AA = 0:      CpoPdr(AA) = "[Empresa           ][C##            ][" + V_EstMovimento + ".Empresa      ][Empresa           ]"
    AA = AA + 1: CpoPdr(AA) = "[Data              ][D##/##/####    ][" + V_EstMovimento + ".Data         ][Data              ]"
    AA = AA + 1: CpoPdr(AA) = "[Inicial           ][N              ][" + V_EstMovimento + ".Inicial      ][Inicial           ]"
    AA = AA + 1: CpoPdr(AA) = "[InicialCM         ][N              ][" + V_EstMovimento + ".InicialCM    ][InicialCM         ]"
    AA = AA + 1: CpoPdr(AA) = "[InicialTotal      ][N              ][" + V_EstMovimento + ".InicialTotal ][InicialTotal      ]"
    AA = AA + 1: CpoPdr(AA) = "[Quantidade        ][N              ][" + V_EstMovimento + ".Quantidade   ][Quantidade        ]"
    AA = AA + 1: CpoPdr(AA) = "[Unitario          ][N              ][" + V_EstMovimento + ".Unitario     ][Unitario          ]"
    AA = AA + 1: CpoPdr(AA) = "[Ipi               ][N              ][" + V_EstMovimento + ".Ipi          ][Ipi               ]"
    AA = AA + 1: CpoPdr(AA) = "[Icms              ][N              ][" + V_EstMovimento + ".Icms         ][Icms              ]"
    AA = AA + 1: CpoPdr(AA) = "[PisCofins         ][N              ][" + V_EstMovimento + ".PisCofins    ][PisCofins              ]"
    AA = AA + 1: CpoPdr(AA) = "[SegFrete          ][N              ][" + V_EstMovimento + ".SegFrete     ][SegFrete          ]"
    AA = AA + 1: CpoPdr(AA) = "[Custo             ][N              ][" + V_EstMovimento + ".Custo        ][Custo             ]"
    AA = AA + 1: CpoPdr(AA) = "[CustoTotal        ][N              ][" + V_EstMovimento + ".CustoTotal   ][CustoTotal        ]"
    AA = AA + 1: CpoPdr(AA) = "[Final             ][N              ][" + V_EstMovimento + ".Final        ][Final             ]"
    AA = AA + 1: CpoPdr(AA) = "[FinalCM           ][N              ][" + V_EstMovimento + ".FinalCM      ][FinalCM           ]"
    AA = AA + 1: CpoPdr(AA) = "[FinalTotal        ][N              ][" + V_EstMovimento + ".FinalTotal   ][FinalTotal        ]"
    AA = AA + 1: CpoPdr(AA) = "[Tipo              ][C              ][EstMovimentoTipo.Codigo||'-'||EstMovimentoTipo.Tipo ][Tipo              ]"
    AA = AA + 1: CpoPdr(AA) = "[Gems              ][C################      ][" + V_EstMovimento + ".Gems         ][Gems              ]"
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
        SqlBase = SqlBase + CpoTab(A) + " AS " + CpoGrd
        If AA <> A Then SqlBase = SqlBase + "," + Chr(13) Else SqlBase = SqlBase + " " + Chr(13)
    Next A
    SqlFrom = SqlFrom + "EstMovimentoTipo," + V_EstMovimento + Chr(13)
    SqlJoin = "WHERE EstMovimentoTipo.Tipo =" + V_EstMovimento + ".Tipo"
    If InStr(UCase(SqlJoin), "WHERE") <> 0 Then
        SqlWhere = "AND" + Chr(13)
    Else
        SqlWhere = "WHERE" + Chr(13)
    End If
    SqlBase = SqlBase + SqlFrom + " " + SqlJoin
    SqlSelecionado = SqlBase
End Sub
Private Sub CmdX2_Click()
    DBGrid1.HeadFont.Size = DBGrid1.HeadFont.Size * 1.2
    DBGrid1.Font.Size = DBGrid1.Font.Size * 1.2
    For A = 0 To AA
        DBGrid1.Columns(A).Width = DBGrid1.Columns(A).Width * 1.2
    Next A
End Sub
Private Sub CmdD2_Click()
    DBGrid1.HeadFont.Size = DBGrid1.HeadFont.Size / 1.2
    DBGrid1.Font.Size = DBGrid1.Font.Size / 1.2
    For A = 0 To AA
        DBGrid1.Columns(A).Width = DBGrid1.Columns(A).Width / 1.2
    Next A
End Sub
Private Sub Filtrar()
    Dim SqlTmp As String
    If TxtProduto = "" Then Exit Sub
    If TxtEmpresa = "" Then Exit Sub
    MascTip = "##/##/####": MascCpo = TxtDtMin: Mascara: DtMin = MascRetSql
    MascTip = "##/##/####": MascCpo = TxtDtMax: Mascara: DtMax = MascRetSql
    '***************************************************************************
    Screen.MousePointer = vbHourglass
    '***************************************************************************
    SQL = ""
    If OptFisFin(0).Value = True Or OptFisFin(1).Value = True Then
         If ChkAjustado.Value = 1 Then
             SQL = SQL + " AND " + Chr(13)
             SQL = SQL + " CustoOk = " + MSqlStr("X") + Chr(13)
         End If
     End If
     SQL = SQL + " AND " + Chr(13)
     SQL = SQL + " Produto = " + AspTip + TxtProduto + AspTip + Chr(13)
     SQL = SQL + " AND " + Chr(13)
     SQL = SQL + " Empresa = " + AspTip + TxtEmpresa + AspTip
    '***************************************************************************
    Call View_EstMovimento(TxtDtMin, TxtDtMax, SQL)
    '***************************************************************************
    Screen.MousePointer = 0
    '***************************************************************************
    SQL = SqlBase
    Data1.RecordSource = SQL + " ORDER BY Empresa,Data,Tipo,Registro,Gems"
    Data1.Refresh
    ListaResumo.Clear
    SqlDataGeral = SQL
    If OptFisFin(0).Value = True Or OptFisFin(1).Value = True Then
        '************************************************************************************************************************
         EstoqueEmpresa = TxtEmpresa
         EstoqueProduto = TxtProduto
        '****************************************************************************************************************************
        Call VerEstoque("EstMovimento", EstoqueEmpresa, EstoqueProduto, TxtDtMin, "Inicial")
        '****************************************************************************************************************************
        Cpo = "INICIAL   "
        Qtd = Right(Space(12) + CStr(EstoqueIniQtd), 12)
        MascTip = "9999999#,####": MascCpo = EstoqueIniUni: Mascara: Uni = MascRet
        MascTip = "9999999#,##": MascCpo = EstoqueIniVlr: Mascara: Tot = MascRet
        ListaResumo.AddItem (Cpo + Qtd + Uni + Tot)
        '************************************************************************************************************************
        SQL = "SELECT Tipo, SUM(Quantidade) AS Qtd ,SUM(CustoTotal) AS Tot FROM " + V_EstMovimento + Chr(13)
        SQL = SQL + " WHERE CustoOk = " + MSqlStr("X") + Chr(13)
        SQL = SQL + " AND   Data BETWEEN " + DtMin + " AND " + DtMax + Chr(13)
        SQL = SQL + " AND   Produto = " + AspTip + TxtProduto + AspTip + Chr(13)
        SQL = SQL + " AND   " + V_EstMovimento + ".Empresa = " + AspTip + TxtEmpresa + AspTip + Chr(13)
        SQL = SQL + " GROUP BY Tipo" + Chr(13)
        SQL = SQL + " ORDER BY Tipo"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Cpo = Left(TblCons("Tipo") + Space(10), 10)
                Qtd = Right(Space(12) + CStr(TblCons("Qtd")), 12)
                If TblCons("Qtd") <> 0 Then
                    MascTip = "9999999#,####": MascCpo = MVal(TblCons("Tot")) / MVal(TblCons("Qtd")) + 0.00005: Mascara
                Else
                    MascTip = "9999999#,####": MascCpo = "0": Mascara
                End If
                Uni = MascRet
                MascTip = "9999999#,##": MascCpo = MVal(TblCons("Tot")): Mascara
                Tot = MascRet
                ListaResumo.AddItem (Cpo + Qtd + Uni + Tot)
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        EstoqueEmpresa = TxtEmpresa
        EstoqueProduto = TxtProduto
        '************************************************************************************************************************
        Call VerEstoque("EstMovimento", EstoqueEmpresa, EstoqueProduto, TxtDtMax, "Final")
        '************************************************************************************************************************
        Cpo = "FINAL     "
        Qtd = Right(Space(12) + CStr(EstoqueFimQtd), 12)
        MascTip = "9999999#,####": MascCpo = EstoqueFimUni: Mascara: Uni = MascRet
        MascTip = "9999999#,##": MascCpo = EstoqueFimVlr: Mascara: Tot = MascRet
        ListaResumo.AddItem (Cpo + Qtd + Uni + Tot)
        '************************************************************************************************************************
    End If
    If OptFisFin(2).Value = True Then
        Dim CadProBlq As TCadProBlq
        '************************************************************************************************************************
        Dim LisOnLine(9999) As String
        '************************************************************************************************************************
        SQL = "SELECT MAX(Data) FROM " + V_EstMovimento + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + DtMin + " AND " + DtMax + Chr(13)
        SQL = SQL + " AND   Produto = " + AspTip + TxtProduto + AspTip + Chr(13)
        SQL = SQL + " AND   Empresa = " + AspTip + TxtEmpresa + AspTip + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxData = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = "SELECT EstGems.Data AS Data,EstGems.TipoGems AS Tipo,EstGems.EmpresaEntrada AS EmpresaEntrada,SUM(EstGemsItem.Quantidade*EstGemsItem.Embalagem) AS Qtd FROM EstGems,EstGemsItem" + Chr(13)
        SQL = SQL + " WHERE EstGems.Registro=EstGemsItem.Registro" + Chr(13)
        SQL = SQL + " AND   EstGems.EstoqueOk IS NULL" + Chr(13)
        SQL = SQL + " AND   EstGems.Data >=" + MSqlDat(MaxData) + Chr(13)
        SQL = SQL + " AND   EstGemsItem.Produto = " + AspTip + TxtProduto + AspTip + Chr(13)
        SQL = SQL + " AND   EstGems.Empresa = " + AspTip + TxtEmpresa + AspTip + Chr(13)
        SQL = SQL + " GROUP BY EstGems.Data,EstGems.TipoGems,EstGems.EmpresaEntrada" + Chr(13)
        SQL = SQL + " ORDER BY EstGems.Data,EstGems.TipoGems,EstGems.EmpresaEntrada"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Lis = 0
        While Not (TblCons.EOF)
            Tipo = TblCons("Tipo")
            '********************************************************************************************************************
            EE = TblCons("EmpresaEntrada")
            '********************************************************************************************************************
            QtdZero = "           "
            Quantidade = Right(Space(12) + CStr(TblCons("Qtd")), 12)
            '********************************************************************************************************************
            Cpo = Format(TblCons("Data"), "YYMMDD") + " "
            If Tipo = "1" Then Cpo = Cpo + "1 COMPRAS         " + Quantidade + QtdZero
            If Tipo = "2" And EE = TxtEmpresa Then Cpo = Cpo + "2 TR.ENTRADA      " + Quantidade + QtdZero
            If Tipo = "2" And EE <> TxtEmpresa Then Cpo = Cpo + "3 TR.SAIDA        " + Quantidade + QtdZero
            If Tipo = "3" Then Cpo = Cpo + "4 ENTR.DVS        " + Quantidade + QtdZero
            If Tipo = "4" Then Cpo = Cpo + "5 SAIDA.DVS       " + Quantidade + QtdZero
            If Tipo = "6" Then Cpo = Cpo + "6 DEVOLUÇÃO       " + Quantidade + QtdZero
            If Tipo = "7" Then Cpo = Cpo + "7 SAIDA.FAT       " + Quantidade + QtdZero
            If Tipo = "5" Then Cpo = Cpo + "9 INVENTARIO      " + Quantidade + QtdZero
            LisOnLine(Lis) = Cpo: Lis = Lis + 1
            '********************************************************************************************************************
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
        Dt = Format(CDate(MaxData) + 1, "DD/MM/YY")
1000
        Arq = "F:\ONLINE\LOJA" + TxtEmpresa + "\CADPRO" + Left(Dt, 2) + ".BLQ"
        Open Arq For Random Shared As #1 Len = 4
        Get 1, Val(Left(TxtProduto, 5)), CadProBlq
        Qtd = CVMS(CadProBlq.CadProBlq_Bloqueio)
        Close #1
        If Qtd > 0 Then
            Quantidade = Right(Space(12) + "-" + CStr(Qtd), 12)
            Cpo = Format(CDate(Dt), "YYMMDD") + " "
            Cpo = Cpo + "8 SAIDA.BLQ       " + QtdZero + Quantidade
            LisOnLine(Lis) = Cpo: Lis = Lis + 1
        End If
        Dt = Format(CDate(Dt) + 1, "DD/MM/YY")
        If CDate(Dt) <= CDate(Date) Then GoTo 1000
        '************************************************************************************************************************
        EstoqueEmpresa = TxtEmpresa
        EstoqueProduto = TxtProduto
        '************************************************************************************************************************
        Call VerEstoque("EstMovimento", EstoqueEmpresa, EstoqueProduto, Format(DtMin, "DD/MM/YYYY"), "Final")
        '************************************************************************************************************************
        QtdFinal = EstoqueFimQtd
        '************************************************************************************************************************
        Quantidade = Right(Space(12) + CStr(QtdFinal), 12)
        ListaResumo.AddItem (Format(CDate(MaxData) + 1, "DD/MM/YY") + "                 " + Quantidade + " INICIAL")
        '************************************************************************************************************************
        For A = 0 To Lis - 1
            For B = A + 1 To Lis
                If LisOnLine(A) > LisOnLine(B) Then
                    Cpo = LisOnLine(B)
                    LisOnLine(B) = LisOnLine(A)
                    LisOnLine(A) = Cpo
                End If
            Next B
        Next A
        For A = 0 To Lis
            If MVal(Mid(LisOnLine(A), 5, 2)) <> 0 Then
                Cpo = Mid(LisOnLine(A), 5, 2) + "/" + Mid(LisOnLine(A), 3, 2) + "/" + Mid(LisOnLine(A), 1, 2)
                Ent = Mid(LisOnLine(A), 26, 12)
                Sai = Mid(LisOnLine(A), 40, 12)
                Qtd = MVal(Ent) + MVal(Sai)
                Qtd = Right(Space(12) + CStr(Qtd), 12)
                Quantidade = MVal(Quantidade) + Qtd
                Quantidade = Right(Space(12) + CStr(Quantidade), 12)
                Cpo = Cpo + "     " + Replace(Qtd, "-", " ") + Quantidade
                Cpo = Cpo + Mid(LisOnLine(A), 9, 10)
                ListaResumo.AddItem (Cpo)
            End If
        Next A
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    DBGrid1.SetFocus
End Sub

Private Sub CmdImprimir_Click()
    If SqlDataGeral = "" Then
        MsgBox "Faça um filtro para que seja exportado para planilha arquivo Texto", vbCritical, "Atenção ..."
        TxtProduto.SetFocus
        Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SqlDataGeral + " ORDER BY Empresa,Data,Tipo,Registro,Gems")
    '****************************************************************************************************************************
    '********************************************* TAMANHO MAIOR COLUNA *********************************************************
    '****************************************************************************************************************************
    Dim TamCol(999)
    ColTab = 0
    For A = 0 To AA
        If Left(CpoMas(A), 1) = "D" Then TamCol(ColTab) = 10
        If Len(CpoDes(A)) > TamCol(ColTab) Then TamCol(ColTab) = Len(CpoDes(A))
        ColTab = ColTab + 1
    Next A
      '****************************************************************************************************************************
    TblCons.MoveFirst
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ColTab = 0
            For A = 0 To AA
                If Len(DBGrid1.Columns(A)) > TamCol(ColTab) Then TamCol(ColTab) = Len(DBGrid1.Columns(A))
                ColTab = ColTab + 1
            Next A
            TblCons.MoveNext
        Wend
    End If
    TamTotal = 0: QtdCol = 0
    For A = 0 To AA
        If DBGrid1.Columns(A).Visible = True Then
           QtdCol = QtdCol + 1
           TamTotal = TamTotal + TamCol(A) + 1
        End If
    Next A
    If TamTotal < 115 Then
        For A = 0 To AA
            If DBGrid1.Columns(A).Visible = True Then
                TamRes = 115 - TamTotal
                TamAdc = Int(TamRes / QtdCol)
                TamCol(A) = TamCol(A) + TamAdc
                TamTotal = TamTotal + TamAdc
                QtdCol = QtdCol - 1
            End If
        Next A
    End If
    '****************************************************************************************************************************
    '********************************************* GRAVANDO ARQUIVO TEXTO *******************************************************
    '****************************************************************************************************************************
    Open "C:\Linner\BI.TXT" For Output As #1
    '****************************************************************************************************************************
    Print #1, TxtProduto + "-" + LblProdutoDescricao + " UN:" + LblUnidade;
    Print #1, "                                     PERIODO:" + TxtDtMin + " A " + TxtDtMax
    Print #1,
    ColTab = 0
    For A = 0 To AA
        If DBGrid1.Columns(A).Visible = True Then
            If DBGrid1.Columns(A).Alignment = 0 Then Print #1, Left(CStr(CpoDes(A)) + Space(TamCol(A)), TamCol(A)) + " ";
            If DBGrid1.Columns(A).Alignment = 1 Then Print #1, Right(Space(TamCol(ColTab)) + CStr(CpoDes(A)), TamCol(A)) + " ";
            If DBGrid1.Columns(A).Alignment = 2 Then Print #1, MCenterSt(CStr(CpoDes(A)), TamCol(A)) + " ";
        End If
        ColTab = ColTab + 1
    Next A
    Print #1,
    On Error Resume Next
    TblCons.MoveFirst
    On Error GoTo 0
    '****************************************************************************************************************************
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            LngLinha = LngLinha + 1
            ColTab = 0
            For A = 0 To AA
                Cpo = ""
                If Not (IsNull(TblCons(ColTab))) Then
                    If Left(CpoMas(A), 1) = "D" Then
                        MascTip = "##/##/####": MascCpo = TblCons(ColTab): Mascara: Cpo = MCenterSt(MascRet, TamCol(ColTab))
                    Else
                        If Left(CpoMas(A), 1) = "N" Then
                            If InStr(DBGrid1.Columns(A).NumberFormat, "0") <> 0 Then
                               Cpo = TblCons(ColTab)
                               Cpo = MFormat(Cpo, Right("999999999" + Replace(DBGrid1.Columns(A).NumberFormat, "0", "#"), TamCol(A)))
                            End If
                        Else
                            Cpo = TblCons(ColTab)
                        End If
                    End If
                End If
                If DBGrid1.Columns(A).Visible = True Then
                    If DBGrid1.Columns(A).Alignment = 0 Then Print #1, Left(CStr(Cpo) + Space(TamCol(A)), TamCol(A)) + " ";
                    If DBGrid1.Columns(A).Alignment = 1 Then Print #1, Right(Space(TamCol(A)) + CStr(Cpo), TamCol(A)) + " ";
                    If DBGrid1.Columns(A).Alignment = 2 Then Print #1, MCenterSt(CStr(Cpo), TamCol(A)) + " ";
                End If
                ColTab = ColTab + 1
            Next A
            Print #1,
            TblCons.MoveNext
        Wend
    End If
    Print #1,
    Print #1,
    Print #1, "* * * * * * * * * * *  R E S U M O  * * * * * * * * * * *  "
    Print #1,
    Print #1, Mid(LblListaResumo, 2)
    For A = 0 To ListaResumo.ListCount
        Print #1, ListaResumo.List(A)
    Next A
    Close #1
    Set TblCons = Nothing
    Screen.MousePointer = 0
    RetVal = Shell("NotePad C:\LINNER\BI.TXT", vbMaximizedFocus)
End Sub
Private Sub CmdSair_Click()
    Unload Me
End Sub
Private Sub TxtEmpresa_GotFocus()
    TxtEmpresa.SelStart = 0
    TxtEmpresa.SelLength = Len(TxtEmpresa)
End Sub
Private Sub TxtEmpresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEmpresa = ""
        FocoPoint = True
        Set Foco = Me.TxtEmpresa
        FrmGridCadEmpresa.Show
    End If
End Sub
Private Sub TxtEmpresa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        MascTip = "##": MascCpo = TxtEmpresa: Mascara: TxtEmpresa = MascRet
        If MVal(TxtEmpresa) = 0 Then Unload Me: Exit Sub
        If (Val(TxtEmpresa) > 50 And TxtSenha <> Senha) Then
            MsgBox "Não cadastrado", vbCritical, "Atenção  !!!"
            If TxtEmpresa = "" Then TxtEmpresa = "01"
            LblFantasia = ""
            TxtEmpresa.SetFocus
            Exit Sub
        End If
        SQLEmpresa = "SELECT * FROM CadEmpresa WHERE Codigo= " + AspTip + TxtEmpresa + AspTip
        Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
        If TblCadEmpresa.EOF Then
            MsgBox "Não cadastrado", vbCritical, "Atenção  !!!"
            LblFantasia = ""
            TxtEmpresa.SetFocus
            Exit Sub
        End If
        SendKeys "{TAB}"
    End If
    If KeyAscii = 27 Then Unload Me
    Data1.RecordSource = "SELECT 1 FROM DUAL "
    Data1.Refresh
    ListaResumo.Clear
    TxtProduto.SetFocus
End Sub
Private Sub TxtProduto_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtProduto.SelStart = 0
    TxtProduto.SelLength = Len(TxtProduto)
    TxtProduto.BackColor = &H80000016
End Sub
Private Sub TxtProduto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProduto = ""
        FocoPoint = True
        Set Foco = Me.TxtProduto
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtProduto_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProduto_LostFocus()
    TxtProduto.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtProduto) <> 0 Then
        If Len(TxtProduto) = 8 Then
            SQL = "SELECT Codigo FROM CadProduto WHERE Classificacao = " + AspTip + TxtProduto + AspTip + " OR ClassificacaoOld = " + AspTip + TxtProduto + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If (TblCons.EOF) Then
                MsgBox "Produto Não Cadastrado", vbExclamation, "Atenção !!!"
                Set TblCons = Nothing
                TxtProduto.SetFocus
                Exit Sub
            Else
                TxtProduto = TblCons("Codigo")
                Set TblCons = Nothing
            End If
        End If
        TxtProduto = PFormat(TxtProduto, "#####-#")
        DescricaoProduto
        Filtrar
    End If
End Sub
Private Sub DescricaoProduto()
    SQL = "SELECT * FROM CadProduto WHERE Codigo = " + AspTip + TxtProduto + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblProdutoDescricao.Caption = TblCons("Nome") + "     [" + TblCons("Classificacao") + "]"
        LblCompraFator = PFormat(TblCons("CompraFator"), "999999#,#####")
        LblUnConversor = TblCons("Unidade")
        LblConversorFator = PFormat(TblCons("ConversorFator"), "999999#,#####")
        LblConversorUnidade = TblCons("ConversorUnidade")
    Else
        LblProdutoDescricao.Caption = ""
        If TxtProduto <> "" Then
            MsgBox "Produto Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtProduto = ""
            TxtProduto.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtDtMin_GotFocus()
    TxtDtMin.SelStart = 0
    TxtDtMin.SelLength = Len(TxtDtMin)
    TxtDtMin.BackColor = &H80000016
End Sub
Private Sub TxtDtMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDtMin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDtMin_LostFocus()
    TxtDtMin.BackColor = &H80000005
    If TxtDtMin <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDtMin: Mascara: TxtDtMin = MascRet
        Filtrar
    End If
End Sub
Private Sub TxtDtMax_GotFocus()
    TxtDtMax.SelStart = 0
    TxtDtMax.SelLength = Len(TxtDtMax)
    TxtDtMax.BackColor = &H80000016
End Sub
Private Sub TxtDtMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDtMax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDtMax_LostFocus()
    TxtDtMax.BackColor = &H80000005
    If TxtDtMax <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDtMax: Mascara: TxtDtMax = MascRet
        Filtrar
        TxtProduto.SetFocus
    End If
End Sub
Private Sub OptFisFin_Click(Index As Integer)
    For A = 0 To 16
        DBGrid1.Columns(A).Visible = True
    Next A
    If Index = 0 Then
        DBGrid1.Columns(3).Visible = False
        DBGrid1.Columns(4).Visible = False
        DBGrid1.Columns(6).Visible = False
        DBGrid1.Columns(7).Visible = False
        DBGrid1.Columns(8).Visible = False
        DBGrid1.Columns(9).Visible = False
        DBGrid1.Columns(10).Visible = False
        DBGrid1.Columns(11).Visible = False
        DBGrid1.Columns(12).Visible = False
        DBGrid1.Columns(14).Visible = False
        DBGrid1.Columns(15).Visible = False
        LblListaResumo.Caption = " Descrição       Quant.       Médio      Total "
    End If
    If Index = 1 Then
        LblListaResumo.Caption = " Descrição       Quant.       Médio      Total "
    End If
    If Index = 2 Then
        DBGrid1.Columns(3).Visible = False
        DBGrid1.Columns(4).Visible = False
        DBGrid1.Columns(6).Visible = False
        DBGrid1.Columns(7).Visible = False
        DBGrid1.Columns(8).Visible = False
        DBGrid1.Columns(9).Visible = False
        DBGrid1.Columns(10).Visible = False
        DBGrid1.Columns(11).Visible = False
        DBGrid1.Columns(12).Visible = False
        DBGrid1.Columns(14).Visible = False
        DBGrid1.Columns(15).Visible = False
        LblListaResumo.Caption = "  Data              Quant.      Final Obs.      "
    End If
    Filtrar
End Sub
Private Sub Form_Unload(Cancel As Integer)
    SQL = "DROP VIEW " + V_EstMovimento
    AbreTabela.SqlSELECT (SQL)
    ControlFormOk = False
    ServerOk = ""
End Sub
