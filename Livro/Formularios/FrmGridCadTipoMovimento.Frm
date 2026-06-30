VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form FrmGridCadTipoMovimento 
   Caption         =   "Consulta do Cadastro de Tipo de Movimentos"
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
   Icon            =   "FrmGridCadTipoMovimento.frx":0000
   LinkTopic       =   "Form7"
   LockControls    =   -1  'True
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
      Bindings        =   "FrmGridCadTipoMovimento.frx":030A
      Height          =   5355
      Left            =   60
      TabIndex        =   11
      Top             =   120
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   9446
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
      ColumnCount     =   34
      BeginProperty Column00 
         DataField       =   "CODIGO"
         Caption         =   "Cod"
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
         DataField       =   "NOME"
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
      BeginProperty Column02 
         DataField       =   "VINCULO"
         Caption         =   "Vinc"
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
         DataField       =   "GRUPO"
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
      BeginProperty Column04 
         DataField       =   "GRUPONOME"
         Caption         =   "Descr.Grupo"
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
         DataField       =   "CONTABILIDADE"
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
      BeginProperty Column06 
         DataField       =   "DEBITE"
         Caption         =   "Debite"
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
         DataField       =   "CREDITE"
         Caption         =   "Credite"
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
         DataField       =   "CF"
         Caption         =   "Cta.Finac"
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
         DataField       =   "CFOP"
         Caption         =   "Cfop"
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
         DataField       =   "ICMS"
         Caption         =   "Icms"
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
         DataField       =   "PIS"
         Caption         =   "Pis"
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
         DataField       =   "COFINS"
         Caption         =   "Cofins"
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
         DataField       =   "IPI"
         Caption         =   "Ipi"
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
         DataField       =   "IRRF"
         Caption         =   "Irrf"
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
         DataField       =   "INSS"
         Caption         =   "Inss"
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
         DataField       =   "VISTA"
         Caption         =   "Vis"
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
         DataField       =   "PRAZO"
         Caption         =   "Prz"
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
         DataField       =   "COMISSAO"
         Caption         =   "Com"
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
         DataField       =   "ESTOQUESAIDA"
         Caption         =   "Sai"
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
         DataField       =   "ESTOQUEENTRADA"
         Caption         =   "Ent"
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
         DataField       =   "ESTOQUESAIDADV"
         Caption         =   "SDv"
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
         DataField       =   "ESTOQUEENTRADADV"
         Caption         =   "EDv"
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
         DataField       =   "LIVROSICMS"
         Caption         =   "Icms"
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
         DataField       =   "LIVROSIPI"
         Caption         =   "Ipi"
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
         DataField       =   "LIVROSDIP"
         Caption         =   "Dip"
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
         DataField       =   "LIVROSPS"
         Caption         =   "PS"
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
         DataField       =   "LIVROSM3"
         Caption         =   "M3"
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
         DataField       =   "RECEBER"
         Caption         =   "Rec"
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
      BeginProperty Column29 
         DataField       =   "PAGAR"
         Caption         =   "Pag"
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
      BeginProperty Column30 
         DataField       =   "FINANCEIRO"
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
      BeginProperty Column31 
         DataField       =   "CUSTO"
         Caption         =   "Cus"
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
      BeginProperty Column32 
         DataField       =   "OUTRA_4"
         Caption         =   "Razão"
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
      BeginProperty Column33 
         DataField       =   "EMBALAGEMUNITARIA"
         Caption         =   "Emb"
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
            ColumnWidth     =   404,787
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   5400
         EndProperty
         BeginProperty Column02 
            Alignment       =   2
            ColumnWidth     =   480,189
         EndProperty
         BeginProperty Column03 
            Alignment       =   2
            ColumnWidth     =   510,236
         EndProperty
         BeginProperty Column04 
         EndProperty
         BeginProperty Column05 
            Alignment       =   2
            ColumnWidth     =   434,835
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1049,953
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   1035,213
         EndProperty
         BeginProperty Column08 
            Alignment       =   2
            ColumnWidth     =   824,882
         EndProperty
         BeginProperty Column09 
            Alignment       =   2
            ColumnWidth     =   434,835
         EndProperty
         BeginProperty Column10 
            Alignment       =   2
            ColumnWidth     =   420,095
         EndProperty
         BeginProperty Column11 
            Alignment       =   2
            ColumnWidth     =   434,835
         EndProperty
         BeginProperty Column12 
            Alignment       =   2
            ColumnWidth     =   510,236
         EndProperty
         BeginProperty Column13 
            Alignment       =   2
            ColumnWidth     =   450,142
         EndProperty
         BeginProperty Column14 
            Alignment       =   2
            ColumnWidth     =   464,882
         EndProperty
         BeginProperty Column15 
            Alignment       =   2
            ColumnWidth     =   464,882
         EndProperty
         BeginProperty Column16 
            Alignment       =   2
            ColumnWidth     =   374,74
         EndProperty
         BeginProperty Column17 
            Alignment       =   2
            ColumnWidth     =   374,74
         EndProperty
         BeginProperty Column18 
            Alignment       =   2
            ColumnWidth     =   374,74
         EndProperty
         BeginProperty Column19 
            Alignment       =   2
            ColumnWidth     =   374,74
         EndProperty
         BeginProperty Column20 
            Alignment       =   2
            ColumnWidth     =   374,74
         EndProperty
         BeginProperty Column21 
            Alignment       =   2
            ColumnWidth     =   374,74
         EndProperty
         BeginProperty Column22 
            Alignment       =   2
            ColumnWidth     =   374,74
         EndProperty
         BeginProperty Column23 
            Alignment       =   2
            ColumnWidth     =   374,74
         EndProperty
         BeginProperty Column24 
            Alignment       =   2
            ColumnWidth     =   374,74
         EndProperty
         BeginProperty Column25 
            Alignment       =   2
            ColumnWidth     =   374,74
         EndProperty
         BeginProperty Column26 
            Alignment       =   2
            ColumnWidth     =   374,74
         EndProperty
         BeginProperty Column27 
            Alignment       =   2
            ColumnWidth     =   360
         EndProperty
         BeginProperty Column28 
            Alignment       =   2
            ColumnWidth     =   434,835
         EndProperty
         BeginProperty Column29 
            Alignment       =   2
            ColumnWidth     =   374,74
         EndProperty
         BeginProperty Column30 
            Alignment       =   2
            ColumnWidth     =   374,74
         EndProperty
         BeginProperty Column31 
            Alignment       =   2
            ColumnWidth     =   374,74
         EndProperty
         BeginProperty Column32 
            Alignment       =   2
            ColumnWidth     =   374,74
         EndProperty
         BeginProperty Column33 
            Alignment       =   2
            ColumnWidth     =   374,74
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
      Picture         =   "FrmGridCadTipoMovimento.frx":031E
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
      Picture         =   "FrmGridCadTipoMovimento.frx":0638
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
      Picture         =   "FrmGridCadTipoMovimento.frx":0BD2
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
      Picture         =   "FrmGridCadTipoMovimento.frx":116C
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
Attribute VB_Name = "FrmGridCadTipoMovimento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CpoDes(35) As String
Dim CpoMas(35) As String
Dim CpoPdr(35) As String
Dim CpoTab(35) As String
'*********************************************************************************************************************************
Dim SelCpo As String
Dim SelCol As String
Dim SelMas As String
'*********************************************************************************************************************************
Dim SqlBase As String
Dim SqlFrom As String
Dim SqlSelecionado As String
Dim SqlWhere As String
'****************************************************************************************************************************
Dim WithEvents TblGrid  As Recordset
Attribute TblGrid.VB_VarHelpID = -1
'*********************************************************************************************************************************
Dim TblCadTipoMovimento As Recordset
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Dim Tipo As String
Private Sub Form_Load()
   '****************************************************************************************************************************
   Set TblGrid = New Recordset
   '****************************************************************************************************************************
    ServerOk = "OK"
    Tipo = Transfer: Transfer = ""
    Tabela
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show: DoEvents
    LblOpcao = "Nome"
    CmdFiltrar.Visible = True
    CmdOrdem.Visible = False
    CmdOrdemDes.Visible = False
    LblOrdem.Visible = False
    TxtParte = ""
    DBGrid1.Col = 1
    DispGrid
End Sub
Private Sub Tabela()
    '****************************************************************************************************************************
    '                          [Descrição]     [Mascara]        [Tabela.Campo]       [CampoGrid]
    '****************************************************************************************************************************
    AA = 0:      CpoPdr(AA) = "[Codigo        ][C###           ][CadTipoMovimento.Codigo           ][Codigo           ]"
    AA = AA + 1: CpoPdr(AA) = "[Nome          ][L              ][CadTipoMovimento.Nome             ][Nome             ]"
    AA = AA + 1: CpoPdr(AA) = "[Vinculo       ][C###           ][CadTipoMovimento.Vinculo          ][Vinculo          ]"
    AA = AA + 1: CpoPdr(AA) = "[Grupo         ][C##            ][CadTipoMovimento.Grupo            ][Grupo            ]"
    AA = AA + 1: CpoPdr(AA) = "[Grupo Nome    ][C              ][CadTipoMovimentoGr.Descricao      ][GrupoNome        ]"
    AA = AA + 1: CpoPdr(AA) = "[Contabilidade ][C              ][CadTipoMovimento.Contabilidade    ][Contabilidade    ]"
    AA = AA + 1: CpoPdr(AA) = "[Debite        ][C              ][CadTipoMovimento.Debite           ][Debite           ]"
    AA = AA + 1: CpoPdr(AA) = "[Credite       ][C              ][CadTipoMovimento.Credite          ][Credite          ]"
    AA = AA + 1: CpoPdr(AA) = "[Cta Financeira][C              ][CadTipoMovimento.CF               ][CF               ]"
    AA = AA + 1: CpoPdr(AA) = "[CFOP          ][C              ][CadTipoMovimento.CFOP             ][CFOP             ]"
    AA = AA + 1: CpoPdr(AA) = "[ICMS          ][C              ][CadTipoMovimento.ICMS             ][ICMS             ]"
    AA = AA + 1: CpoPdr(AA) = "[Pis           ][C              ][CadTipoMovimento.Pis              ][Pis              ]"
    AA = AA + 1: CpoPdr(AA) = "[Cofins        ][C              ][CadTipoMovimento.Cofins           ][Cofins           ]"
    AA = AA + 1: CpoPdr(AA) = "[IPI           ][C              ][CadTipoMovimento.IPI              ][IPI              ]"
    AA = AA + 1: CpoPdr(AA) = "[IRRF          ][C              ][CadTipoMovimento.IRRF             ][IRRF             ]"
    AA = AA + 1: CpoPdr(AA) = "[INSS          ][C              ][CadTipoMovimento.INSS             ][INSS             ]"
    AA = AA + 1: CpoPdr(AA) = "[A Vista       ][C              ][CadTipoMovimento.Vista            ][Vista            ]"
    AA = AA + 1: CpoPdr(AA) = "[A Prazo       ][C              ][CadTipoMovimento.Prazo            ][Prazo            ]"
    AA = AA + 1: CpoPdr(AA) = "[Comissão      ][C              ][CadTipoMovimento.Comissao         ][Comissao         ]"
    AA = AA + 1: CpoPdr(AA) = "[Est.Saida     ][C              ][CadTipoMovimento.EstoqueSaida     ][EstoqueSaida     ]"
    AA = AA + 1: CpoPdr(AA) = "[Est.Entrada   ][C              ][CadTipoMovimento.EstoqueEntrada   ][EstoqueEntrada   ]"
    AA = AA + 1: CpoPdr(AA) = "[Est.Saidas Dvs][C              ][CadTipoMovimento.EstoqueSaidaDv   ][EstoqueSaidaDv   ]"
    AA = AA + 1: CpoPdr(AA) = "[Est.Entradas Dvs][C            ][CadTipoMovimento.EstoqueEntradaDv ][EstoqueEntradaDv ]"
    AA = AA + 1: CpoPdr(AA) = "[Livros Icms   ][C              ][CadTipoMovimento.LivrosIcms       ][LivrosIcms       ]"
    AA = AA + 1: CpoPdr(AA) = "[Livros Ipi    ][C              ][CadTipoMovimento.LivrosIpi        ][LivrosIpi        ]"
    AA = AA + 1: CpoPdr(AA) = "[Livros Dip    ][C              ][CadTipoMovimento.LivrosDip        ][LivrosDip        ]"
    AA = AA + 1: CpoPdr(AA) = "[Livros PS     ][C              ][CadTipoMovimento.LivrosPs         ][LivrosPs         ]"
    AA = AA + 1: CpoPdr(AA) = "[Livros M3     ][C              ][CadTipoMovimento.LivrosM3         ][LivrosM3         ]"
    AA = AA + 1: CpoPdr(AA) = "[A Receber     ][C              ][CadTipoMovimento.Receber          ][Receber          ]"
    AA = AA + 1: CpoPdr(AA) = "[A Pagar       ][C              ][CadTipoMovimento.Pagar            ][Pagar            ]"
    AA = AA + 1: CpoPdr(AA) = "[Financeiro    ][C              ][CadTipoMovimento.Financeiro       ][Financeiro       ]"
    AA = AA + 1: CpoPdr(AA) = "[Custo         ][C              ][CadTipoMovimento.Custo            ][Custo            ]"
    AA = AA + 1: CpoPdr(AA) = "[Outra_4       ][C              ][CadTipoMovimento.Outra_4          ][Outra_4          ]"
    AA = AA + 1: CpoPdr(AA) = "[Embalagem Unitaria][C          ][CadTipoMovimento.EmbalagemUnitaria][EmbalagemUnitaria]"
    '****************************************************************************************************************************
    SqlBase = " SELECT "
    SqlFrom = "FROM "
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
        SqlBase = SqlBase + " " + CpoTab(A) + " AS   " + CpoGrd + Chr(13)
        If AA <> A Then SqlBase = SqlBase + "," Else SqlBase = SqlBase + " "
        If InStr(SqlFrom, Tabels) = 0 And A = 0 Then SqlFrom = SqlFrom + Tabels + Chr(13)
        If InStr(SqlFrom, Tabels) = 0 And A <> 0 Then SqlFrom = SqlFrom + ", " + Tabels
    Next A
    SqlJoin = "WHERE CadTipoMovimentoGr.Codigo = CadTipoMovimento.Grupo "
    If Tipo <> "" Then
        If Tipo = UCase("F") Then SqlJoin = SqlJoin + " AND   Financeiro= 'X'"
        If Tipo = UCase("CXPG") Then SqlJoin = SqlJoin + " AND   CxPgto= 'X'"
        If Tipo = UCase("CXREC") Then SqlJoin = SqlJoin + " AND   CxRecbto= 'X'"
    End If
    If InStr(UCase(SqlJoin), "WHERE") <> 0 Then
        SqlWhere = "AND"
    Else
        SqlWhere = "WHERE"
    End If
    SqlBase = SqlBase + " " + SqlFrom + " " + SqlJoin
    SQL = TradutorPG(SqlBase): SqlSelecionado = SqlBase
    '****************************************************************************************************************************
    DBGrid1.Col = 1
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
    SQL = " SELECT MIN(" + SelCpo + ") AS   " + Mid(SelCpo, InStr(SelCpo, ".") + 1) + " FROM " + MRight(SqlBase, "FROM")
    Set TblCadTipoMovimento = AbreTabela.SqlSELECT(SQL)
    TxtInicial = Trim(TblCadTipoMovimento(Mid(SelCpo, InStr(SelCpo, ".") + 1)))
    Set TblCadTipoMovimento = Nothing
    If Left(SelMas, 1) = "D" Then MascMsg = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
    '****************************************************************************************************************************
    SQL = " SELECT MAX(" + SelCpo + ") AS   " + Mid(SelCpo, InStr(SelCpo, ".") + 1) + " FROM  " + MRight(SqlBase, "FROM")
    Set TblCadTipoMovimento = AbreTabela.SqlSELECT(SQL)
    TxtFinal = Trim(TblCadTipoMovimento(Mid(SelCpo, InStr(SelCpo, ".") + 1)))
    Set TblCadTipoMovimento = Nothing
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
        TxtInicial_LostFocus
        TxtFinal = TxtInicial
        CmdFiltrar.SetFocus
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
        MascMsg = "Nao": MascCpo = TxtFinal: Mascara: TxtFinal = MascRet
        If Right(SelMas, 2) = "-D" Then
            CodDac = TxtFinal: CalcDac: TxtFinal = CodDac
        End If
    End If
    If (Left(SelMas, 1) <> "D" And TxtFinal < TxtInicial) Then
        MsgBox UCase(SelCol + " inicial Maior que " + SelCol + " final"), vbExclamation, "Atenção !!!"
        TxtInicial.SetFocus
    End If
    If Left(SelMas, 1) = "D" Then
        If MVal(TxtFinal) <> 0 Or MVal(TxtInicial) <> 0 Then
            TxtInicial.SetFocus
            Exit Sub
        End If
        If CDate(TxtFinal) < CDate(TxtInicial) Then
            MsgBox UCase(SelCol + " inicial Maior que " + SelCol + " final"), vbExclamation, "Atenção !!!"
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
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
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
        If TxtParte <> "" Then SQL = SQL + SelCpo + " LIKE " + MSqlStr("%" + TxtParte + "%")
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
    SQL = TradutorPG(SQL): SqlSelecionado = SQL
   '****************************************************************************************************************************
   SQL = SQL + " ORDER BY " + SelCpo
   GridRefresh
   '****************************************************************************************************************************
    TxtParte = ""
    TxtInicial = ""
    TxtFinal = ""
    CmdOrdem.Visible = True
    CmdOrdemDes.Visible = True
    LblOrdem.Visible = True
200
    Screen.MousePointer = 0
End Sub
'********************************************************************************************************************************
Private Sub GridRefresh()
    '****************************************************************************************************************************
    On Error Resume Next
    TblGrid.Close
    On Error GoTo 0
    TblGrid.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGrid1.DataSource = TblGrid
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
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
    Cpo = MSqlStr(DBGrid1.Columns(DBGrid1.Col))
    SelMas = CpoMas(DBGrid1.Col)
    SelCpo = CpoTab(DBGrid1.Col)
    If Left(SelMas, 1) = "N" Then
        MascTip = "99999999999999#.##########": MascCpo = DBGrid1.Columns(DBGrid1.Col): Mascara
        Cpo = Trim(MascRet)
    End If
    If Left(SelMas, 1) = "D" Then
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = DBGrid1.Columns(DBGrid1.Col): Mascara
        Cpo = MascRetSql
    End If
    SQL = SQL + " AND " + SelCpo + " = " + Cpo
    SQL = TradutorPG(SQL): SqlSelecionado = SQL
   '****************************************************************************************************************************
   SQL = SQL + " ORDER BY " + SelCpo
   GridRefresh
   '****************************************************************************************************************************
1000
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
   '****************************************************************************************************************************
   SQL = SqlSelecionado + " ORDER BY " + SelCpo
   GridRefresh
   '****************************************************************************************************************************
   Screen.MousePointer = 0
End Sub
Private Sub CmdOrdemDes_Click()
   Screen.MousePointer = vbHourglass
   '****************************************************************************************************************************
   SQL = SqlSelecionado + " ORDER BY " + SelCpo + Desc
   GridRefresh
   '****************************************************************************************************************************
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
    Unload Me
End Sub
Private Sub CmdSair_Click()
    Unload Me
End Sub
Private Sub StartGrid()
    If TxtInicial = "" And TxtFinal = "" Then
        DispGrid
    End If
    SQL = TradutorPG(SqlBase): SqlSelecionado = SqlBase
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    If FocoPoint = False Then Exit Sub
    FocoPoint = False
    Foco = Transfer
    Foco.SetFocus
End Sub

