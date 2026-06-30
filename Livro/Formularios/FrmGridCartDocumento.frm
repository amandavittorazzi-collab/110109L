VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form FrmGridCartDocumento 
   Caption         =   "Consulta do Cadastro de Documentos"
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
   Icon            =   "FrmGridCartDocumento.frx":0000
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
      Picture         =   "FrmGridCartDocumento.frx":030A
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
      Picture         =   "FrmGridCartDocumento.frx":0624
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
      Picture         =   "FrmGridCartDocumento.frx":0BBE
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
      Picture         =   "FrmGridCartDocumento.frx":1158
   End
   Begin Threed.SSOption OptGeral 
      Height          =   195
      Left            =   8280
      TabIndex        =   11
      Top             =   5250
      Width           =   945
      _Version        =   65536
      _ExtentX        =   1667
      _ExtentY        =   344
      _StockProps     =   78
      Caption         =   "GERAL"
      ForeColor       =   8388608
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSOption OptBaixado 
      Height          =   195
      Left            =   4380
      TabIndex        =   12
      Top             =   5250
      Width           =   1245
      _Version        =   65536
      _ExtentX        =   2196
      _ExtentY        =   344
      _StockProps     =   78
      Caption         =   "BAIXADOS"
      ForeColor       =   128
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSOption OptAberto 
      Height          =   195
      Left            =   120
      TabIndex        =   13
      Top             =   5250
      Width           =   1245
      _Version        =   65536
      _ExtentX        =   2196
      _ExtentY        =   344
      _StockProps     =   78
      Caption         =   "ABERTOS"
      ForeColor       =   16384
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Value           =   -1  'True
   End
   Begin MSDataGridLib.DataGrid DBGrid1 
      Bindings        =   "FrmGridCartDocumento.frx":16F2
      Height          =   5175
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   11445
      _ExtentX        =   20188
      _ExtentY        =   9128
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
      ColumnCount     =   22
      BeginProperty Column00 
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
      BeginProperty Column01 
         DataField       =   "REGISTRO"
         Caption         =   "Reg"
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
      BeginProperty Column03 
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
      BeginProperty Column04 
         DataField       =   "NOMEDevedor"
         Caption         =   "Nome do Devedor"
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
         DataField       =   "CNPJCPF"
         Caption         =   "CNPJ/CPF"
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
      BeginProperty Column07 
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
      BeginProperty Column08 
         DataField       =   "PARCIAL"
         Caption         =   "Pc"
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
         DataField       =   "ESPECIE"
         Caption         =   "Es"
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
         DataField       =   "VENCIMENTO"
         Caption         =   "Vencto"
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
      BeginProperty Column11 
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
      BeginProperty Column12 
         DataField       =   "PAGAMENTO"
         Caption         =   "Pgto."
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
      BeginProperty Column13 
         DataField       =   "VALORPAGO"
         Caption         =   "Pgto.Valor"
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
      BeginProperty Column14 
         DataField       =   "VALORJUROS"
         Caption         =   "Juros"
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
      BeginProperty Column15 
         DataField       =   "VALORDESCONTOS"
         Caption         =   "Desconto"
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
      BeginProperty Column17 
         DataField       =   "ASSOCIADONOME"
         Caption         =   "Associado Nome"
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
         DataField       =   "LOCAL"
         Caption         =   "LC"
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
         DataField       =   "LOCALNOME"
         Caption         =   "Local Nome"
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
         DataField       =   "PEDIDO"
         Caption         =   "Pedido"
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            Alignment       =   2
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column01 
            Alignment       =   2
            ColumnWidth     =   524,976
         EndProperty
         BeginProperty Column02 
            Alignment       =   2
            ColumnWidth     =   269,858
         EndProperty
         BeginProperty Column03 
            Alignment       =   2
            ColumnWidth     =   675,213
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   2459,906
         EndProperty
         BeginProperty Column05 
            Alignment       =   2
            ColumnWidth     =   1319,811
         EndProperty
         BeginProperty Column06 
            Alignment       =   2
            ColumnWidth     =   645,165
         EndProperty
         BeginProperty Column07 
            Alignment       =   2
            ColumnWidth     =   675,213
         EndProperty
         BeginProperty Column08 
            Alignment       =   2
            ColumnWidth     =   239,811
         EndProperty
         BeginProperty Column09 
            Alignment       =   2
            ColumnWidth     =   239,811
         EndProperty
         BeginProperty Column10 
            Alignment       =   2
            ColumnWidth     =   675,213
         EndProperty
         BeginProperty Column11 
            Alignment       =   1
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column12 
            Alignment       =   2
            ColumnWidth     =   675,213
         EndProperty
         BeginProperty Column13 
            Alignment       =   1
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column14 
            Alignment       =   1
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column15 
            Alignment       =   1
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column16 
            Alignment       =   2
            ColumnWidth     =   510,236
         EndProperty
         BeginProperty Column17 
            ColumnWidth     =   1319,811
         EndProperty
         BeginProperty Column18 
            Alignment       =   2
            ColumnWidth     =   299,906
         EndProperty
         BeginProperty Column19 
            ColumnWidth     =   1170,142
         EndProperty
         BeginProperty Column20 
            Alignment       =   2
            ColumnWidth     =   569,764
         EndProperty
         BeginProperty Column21 
            ColumnWidth     =   1395,213
         EndProperty
      EndProperty
   End
   Begin VB.Label LblGeral 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   9270
      TabIndex        =   17
      Top             =   5250
      Width           =   2085
   End
   Begin VB.Label LblBaixado 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   5670
      TabIndex        =   16
      Top             =   5250
      Width           =   2085
   End
   Begin VB.Label LblAberto 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   1440
      TabIndex        =   15
      Top             =   5250
      Width           =   2085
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
Attribute VB_Name = "FrmGridCartDocumento"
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
Dim SqlWhere As String
'*********************************************************************************************************************************
Dim TblCartDocumento As Recordset
'*********************************************************************************************************************************

Dim TxtMinimo As String
Private Sub Form_Load()
    ServerOk = "OK"
    Data1.ConnectionString = "Provider=OraOLEDB.Oracle.1;Password=" + SenhaOracle + ";Persist Security Info=True;User ID=" + UsuarioOracle + ";Data Source=" + ServicoOracle
    Data1.CursorLocation = adUseServer
    Tabela
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    LblOpcao = "Documento"
    CmdFiltrar.Visible = True
    CmdOrdem.Visible = False
    CmdOrdemDes.Visible = False
    LblOrdem.Visible = False
    TxtParte = ""
    DispGrid
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    If FocoPoint = False Then Exit Sub
    FocoPoint = False
    Foco = Transfer
    Foco.SetFocus
End Sub
Private Sub Tabela()
    '****************************************************************************************************************************
    '[DescriÇÃO]        [Mascara]        [Tabela.Campo]       [Campogrid]
    '****************************************************************************************************************************
    AA = 0:      CpoPdr(AA) = "[Documento        ][C######-##     ][CartDocumento.Documento          ][Documento             ]"
    AA = AA + 1: CpoPdr(AA) = "[Registro         ][C######        ][CartDocumento.Registro           ][Registro              ]"
    AA = AA + 1: CpoPdr(AA) = "[Empresa          ][C##            ][CartDocumento.Empresa            ][Empresa               ]"
    AA = AA + 1: CpoPdr(AA) = "[Devedor          ][C#####-#       ][CartDocumento.Devedor            ][Devedor               ]"
    AA = AA + 1: CpoPdr(AA) = "[Nome Devedor     ][L              ][CaDDestinatario.Nomefat          ][Nomedevedor           ]"
    AA = AA + 1: CpoPdr(AA) = "[Cnpjcpf          ][C              ][CaDDestinatario.Cnpjcpf          ][Cnpjcpf               ]"
    AA = AA + 1: CpoPdr(AA) = "[Vinculo          ][C#####-#       ][CaDDestinatario.Vinculo          ][Vinculo               ]"
    AA = AA + 1: CpoPdr(AA) = "[Emissao          ][D##/##/####    ][CartDocumento.Emissao            ][Emissao               ]"
    AA = AA + 1: CpoPdr(AA) = "[Parcial          ][C              ][CartDocumento.Parcial            ][Parcial               ]"
    AA = AA + 1: CpoPdr(AA) = "[Especie          ][C              ][CartDocumento.Especie            ][Especie               ]"
    AA = AA + 1: CpoPdr(AA) = "[Vencimento       ][D##/##/####    ][CartDocumento.Vencimento         ][Vencimento            ]"
    AA = AA + 1: CpoPdr(AA) = "[Valor            ][N              ][CartDocumento.Valor              ][Valor                 ]"
    AA = AA + 1: CpoPdr(AA) = "[Pagamento        ][D##/##/####    ][CartDocumento.Pagamento          ][Pagamento             ]"
    AA = AA + 1: CpoPdr(AA) = "[ValorPago        ][N              ][CartDocumento.ValorPago          ][ValorPago             ]"
    AA = AA + 1: CpoPdr(AA) = "[ValorJuros       ][N              ][CartDocumento.ValorJuros         ][ValorJuros            ]"
    AA = AA + 1: CpoPdr(AA) = "[ValorDescontos   ][N              ][CartDocumento.ValorDescontos     ][ValorDescontos        ]"
    AA = AA + 1: CpoPdr(AA) = "[Associado        ][C####          ][CartDocumento.Associado          ][Associado             ]"
    AA = AA + 1: CpoPdr(AA) = "[Nome Associado   ][L              ][CadAssociado.Nome                ][Associadonome         ]"
    AA = AA + 1: CpoPdr(AA) = "[Local            ][C##            ][CartDocumento.Local              ][Local                 ]"
    AA = AA + 1: CpoPdr(AA) = "[Nome Local       ][L              ][CadLocCobranca.Nome              ][Localnome             ]"
    AA = AA + 1: CpoPdr(AA) = "[Pedido           ][C######        ][CartDocumento.Pedido             ][Pedido                ]"
    AA = AA + 1: CpoPdr(AA) = "[Observação       ][L              ][CartDocumento.Observacao         ][Observacao            ]"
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
        SqlBase = SqlBase + CpoTab(A) + " AS " + CpoGrd + Chr(13)
        If AA <> A Then SqlBase = SqlBase + "," + Chr(13) Else SqlBase = SqlBase + " " + Chr(13)
    Next A
    SqlFrom = " FROM " + Chr(13)
    SqlFrom = SqlFrom + " CartDocumento , " + Chr(13)
    SqlFrom = SqlFrom + " CaDDestinatario , " + Chr(13)
    SqlFrom = SqlFrom + " CadAssociado , " + Chr(13)
    SqlFrom = SqlFrom + " CadLocCobranca  " + Chr(13)
    SqlJoin = " WHERE " + Chr(13)
    SqlJoin = SqlJoin + " CaDDestinatario.Codigo = CartDocumento.Devedor " + Chr(13)
    SqlJoin = SqlJoin + " AND " + Chr(13)
    SqlJoin = SqlJoin + " CadAssociado.Codigo = CartDocumento.Associado " + Chr(13)
    SqlJoin = SqlJoin + " AND " + Chr(13)
    SqlJoin = SqlJoin + " CadLocCobranca.Codigo = CartDocumento.Local " + Chr(13)
    '****************************************************************************************************************************
    SqlJoin = SqlJoin + SqlBotao + Chr(13)
    '****************************************************************************************************************************
    If InStr(UCase(SqlJoin), "WHERE") <> 0 Then
        SqlWhere = "AND" + Chr(13)
    Else
        SqlWhere = "WHERE" + Chr(13)
    End If
    SqlBase = SqlBase + SqlFrom + " " + SqlJoin + Chr(13)
    SqlSelecionado = SqlBase + Chr(13)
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
    SQL = "SELECT Min(" + Mid(SelCpo, InStr(SelCpo, " ") + 1) + ") AS " + Mid(SelCpo, InStr(SelCpo, ".") + 1) + " FROM " + Left(SelCpo, InStr(SelCpo, ".") - 1)
    Set TblCartDocumento = AbreTabela.SqlSELECT(SQL)
    TxtInicial = Trim(TblCartDocumento(Mid(SelCpo, InStr(SelCpo, ".") + 1)))
    TxtMinimo = TxtInicial
    Set TblCartDocumento = Nothing
    If Left(SelMas, 1) = "D" Then MascMsg = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
    '****************************************************************************************************************************
    SQL = "SELECT Max(" + Mid(SelCpo, InStr(SelCpo, " ") + 1) + ") AS " + Mid(SelCpo, InStr(SelCpo, ".") + 1) + " FROM " + Left(SelCpo, InStr(SelCpo, ".") - 1)
    Set TblCartDocumento = AbreTabela.SqlSELECT(SQL)
    TxtFinal = Trim(TblCartDocumento(Mid(SelCpo, InStr(SelCpo, ".") + 1)))
    Set TblCartDocumento = Nothing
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
Private Sub OptAberto_Click(Value As Integer)
    SqlSelecionado = Replace(UCase(SqlSelecionado), "AND CartDocumento.PAGAMENTO IS NULL", "")
    SqlSelecionado = Replace(UCase(SqlSelecionado), "AND CartDocumento.PAGAMENTO IS NOT NULL", "")
    Data1.RecordSource = "Select 1 From Dual"
    Data1.Refresh
    TxtInicial = ""
    TxtFinal = ""
    TxtParte = ""
    DispGrid
End Sub
Private Sub OptBaixado_Click(Value As Integer)
    SqlSelecionado = Replace(UCase(SqlSelecionado), "AND CartDocumento.PAGAMENTO IS NULL", "")
    SqlSelecionado = Replace(UCase(SqlSelecionado), "AND CartDocumento.PAGAMENTO IS NOT NULL", "")
    Data1.RecordSource = "Select 1 From Dual"
    Data1.Refresh
    TxtInicial = ""
    TxtFinal = ""
    TxtParte = ""
    DispGrid
End Sub
Private Sub OptGeral_Click(Value As Integer)
    SqlSelecionado = Replace(UCase(SqlSelecionado), "AND CartDocumento.PAGAMENTO IS NULL", "")
    SqlSelecionado = Replace(UCase(SqlSelecionado), "AND CartDocumento.PAGAMENTO IS NOT NULL", "")
    Data1.RecordSource = "Select 1 From Dual"
    Data1.Refresh
    TxtInicial = ""
    TxtFinal = ""
    TxtParte = ""
    DispGrid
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then
        KeyAscii = 0
        If InStr(UCase(LblOpcao), "CNPJ") <> 0 Then TxtInicial = FormatCnpjCpf(TxtInicial)
        SendKeys "{TAB}"
    End If
    If KeyAscii = 27 Then
        KeyAscii = 0
        Transfere
    End If
End Sub
Private Sub TxtInicial_LostFocus()
    If TxtInicial = "" Then Exit Sub
    If TxtMinimo <> TxtInicial Then TxtFinal = TxtInicial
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then
        KeyAscii = 0
        If InStr(UCase(LblOpcao), "CNPJ") <> 0 Then TxtFinal = FormatCnpjCpf(TxtFinal)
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
        MsgBox UCase(SelCol + " inicial Maior que " + SelCol + " final"), vbInformation, "Atenção !!!"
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
    On Error Resume Next: DataGrid.ToolTipText = "TRANSFERIR  [Enter ou Esc]    FILTRO DINÂMICO [Marcar e Clique Duplo]"
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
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
    If OptAberto.Value = True Then SQL = SQL + " AND CartDocumento.Pagamento IS NULL "
    If OptBaixado.Value = True Then SQL = SQL + " AND CartDocumento.Pagamento IS NOT NULL "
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
    If DBGrid1.Col <= 0 Then Exit Sub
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
    SQL = SQL + " AND " + SelCpo + " = " + Cpo
    If OptAberto.Value = True Then SQL = SQL + " AND CartDocumento.Pagamento IS NULL "
    If OptBaixado.Value = True Then SQL = SQL + " AND CartDocumento.Pagamento IS NOT NULL "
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
    SqlSelecionado = Replace(UCase(SqlSelecionado), "AND CartDocumento.PAGAMENTO IS NULL", "")
    SqlSelecionado = Replace(UCase(SqlSelecionado), "AND CartDocumento.PAGAMENTO IS NOT NULL", "")
    If OptAberto.Value = True Then SqlSelecionado = SqlSelecionado + " AND CartDocumento.Pagamento IS NULL "
    If OptBaixado.Value = True Then SqlSelecionado = SqlSelecionado + " AND CartDocumento.Pagamento IS NOT NULL "
    Data1.RecordSource = SqlSelecionado + " ORDER BY " + SelCpo
    Data1.Refresh
    Screen.MousePointer = 0
End Sub
Private Sub CmdOrdemDes_Click()
    Screen.MousePointer = vbHourglass
    SqlSelecionado = Replace(UCase(SqlSelecionado), "AND CartDocumento.PAGAMENTO IS NULL", "")
    SqlSelecionado = Replace(UCase(SqlSelecionado), "AND CartDocumento.PAGAMENTO IS NOT NULL", "")
    If OptAberto.Value = True Then SqlSelecionado = SqlSelecionado + " AND CartDocumento.Pagamento IS NULL "
    If OptBaixado.Value = True Then SqlSelecionado = SqlSelecionado + " AND CartDocumento.Pagamento IS NOT NULL "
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
    Transfer = DBGrid1.Columns(1)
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
    CodDac = Left(CodDac, 5) + "-" + Right(Str(Calcular), 1)
End Sub
