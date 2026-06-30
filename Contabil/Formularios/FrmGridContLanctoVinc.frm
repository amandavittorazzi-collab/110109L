VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form FrmGridContLanctoVinc 
   Caption         =   "Consulta do Cadastro de Lançamentos Contábeis-Vínculos"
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
   Icon            =   "FrmGridContLanctoVinc.frx":0000
   LinkTopic       =   "Form7"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.OptionButton OptPeriodo 
      Caption         =   "Mês"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   0
      Left            =   7830
      TabIndex        =   16
      Top             =   5220
      Value           =   -1  'True
      Width           =   975
   End
   Begin VB.OptionButton OptPeriodo 
      Caption         =   "Ano"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   1
      Left            =   9090
      TabIndex        =   15
      Top             =   5220
      Width           =   975
   End
   Begin VB.OptionButton OptPeriodo 
      Caption         =   "Geral"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   2
      Left            =   10320
      TabIndex        =   14
      Top             =   5220
      Width           =   975
   End
   Begin VB.CommandButton CmdCCusto 
      Caption         =   "ANALISAR POR C,CUSTO"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   7.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   3860
      TabIndex        =   13
      Top             =   5195
      Width           =   3800
   End
   Begin VB.CommandButton CmdLancamento 
      Caption         =   "ANALISAR POR LANÇAMENTOS"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   7.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   36
      TabIndex        =   12
      Top             =   5195
      Width           =   3800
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
      Picture         =   "FrmGridContLanctoVinc.frx":08CA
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
      Picture         =   "FrmGridContLanctoVinc.frx":0BE4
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
      Picture         =   "FrmGridContLanctoVinc.frx":117E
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
      Picture         =   "FrmGridContLanctoVinc.frx":1718
   End
   Begin MSDataGridLib.DataGrid DBGrid1 
      Bindings        =   "FrmGridContLanctoVinc.frx":1CB2
      Height          =   5100
      Left            =   60
      TabIndex        =   11
      Top             =   60
      Width           =   11412
      _ExtentX        =   20135
      _ExtentY        =   8996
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
      ColumnCount     =   21
      BeginProperty Column00 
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
      BeginProperty Column01 
         DataField       =   "DATA"
         Caption         =   "Data"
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
      BeginProperty Column02 
         DataField       =   "LOTE"
         Caption         =   "Lote"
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
         DataField       =   "Vinculo"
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
      BeginProperty Column04 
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
      BeginProperty Column05 
         DataField       =   "DEBITECONTA"
         Caption         =   "Deb.Classificação"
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
      BeginProperty Column07 
         DataField       =   "CREDITECONTA"
         Caption         =   "Cre.Classificação"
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
         DataField       =   "ValorLcto"
         Caption         =   "Valor Lançamento"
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
         DataField       =   "Sequencia"
         Caption         =   "Sequencia"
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
      BeginProperty Column11 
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
      BeginProperty Column12 
         DataField       =   "TipoNome"
         Caption         =   "Tipo Nome"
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
         DataField       =   "RefReg"
         Caption         =   "Ref.Reg"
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
         DataField       =   "EmprReg"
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
      BeginProperty Column15 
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
      BeginProperty Column16 
         DataField       =   "RefCod"
         Caption         =   "Ref.Cod"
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
         DataField       =   "RefNom"
         Caption         =   "Ref.Nom"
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
         DataField       =   "RefCpf"
         Caption         =   "Ref.Cnpj/Cpf/Etc"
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
         DataField       =   "RefAux"
         Caption         =   "Ref.Aux"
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
         BeginProperty Column00 
            ColumnWidth     =   989,858
         EndProperty
         BeginProperty Column01 
            Alignment       =   2
            ColumnWidth     =   1019,906
         EndProperty
         BeginProperty Column02 
            Alignment       =   2
            ColumnWidth     =   689,953
         EndProperty
         BeginProperty Column03 
            Alignment       =   2
            ColumnWidth     =   434,835
         EndProperty
         BeginProperty Column04 
            Alignment       =   2
            ColumnWidth     =   675,213
         EndProperty
         BeginProperty Column05 
            Alignment       =   2
            ColumnWidth     =   1500,095
         EndProperty
         BeginProperty Column06 
            Alignment       =   2
            ColumnWidth     =   675,213
         EndProperty
         BeginProperty Column07 
            Alignment       =   2
            ColumnWidth     =   1500,095
         EndProperty
         BeginProperty Column08 
            Alignment       =   1
            ColumnWidth     =   1289,764
         EndProperty
         BeginProperty Column09 
            Alignment       =   2
            ColumnWidth     =   870,236
         EndProperty
         BeginProperty Column10 
            Alignment       =   1
         EndProperty
         BeginProperty Column11 
            Alignment       =   2
            ColumnWidth     =   450,142
         EndProperty
         BeginProperty Column12 
            ColumnWidth     =   2069,858
         EndProperty
         BeginProperty Column13 
         EndProperty
         BeginProperty Column14 
            ColumnWidth     =   420,095
         EndProperty
         BeginProperty Column15 
         EndProperty
         BeginProperty Column16 
         EndProperty
         BeginProperty Column17 
            ColumnWidth     =   3000,189
         EndProperty
         BeginProperty Column18 
            ColumnWidth     =   1860,095
         EndProperty
         BeginProperty Column19 
         EndProperty
         BeginProperty Column20 
         EndProperty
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
Attribute VB_Name = "FrmGridContLanctoVinc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CpoDes(20) As String
Dim CpoMas(20) As String
Dim CpoPdr(20) As String
Dim CpoTab(20) As String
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
Dim TblCadProduto As Recordset
'*********************************************************************************************************************************

'*********************************************************************************************************************************
Private ToolTip As cTooltip
'*********************************************************************************************************************************
Private Sub Form_Load()
    Screen.MousePointer = vbHourglass
    ServerOk = "OK"
    Data1.ConnectionString = Conn
    Data1.CursorLocation = adUseServer
    Tabela
    Me.Height = 6885
    Me.Width = 11595
     Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    Me.Show
    DoEvents
    LblOpcao = "Código"
    CmdFiltrar.Visible = True
    CmdOrdem.Visible = False
    CmdOrdemDes.Visible = False
    LblOrdem.Visible = False
    TxtParte = ""
    DispGrid
    ToolMensagem
    Screen.MousePointer = 0
End Sub
Private Sub ToolMensagem()
    '******* TOOLTIPMULTIPLAS LINHAS ************
    Dim ToolTipFont As New StdFont
    ToolTipFont.Name = "Courier New"
    ToolTipFont.Size = 8
    Set ToolTip = New cTooltip
    With ToolTip
        .Create Me.hwnd
        .MaxWidth = 600       ' In Pixels
        .VisibleTime = 10000  ' In Milliseconds, 2000 = 2 seconds
        .DelayTime = 500      ' In Milliseconds
        .AddControl TxtParte, "Digite palavra completa ou abreviada" + vbCrLf + "com ponto em qualquer ordem ..." + vbCrLf + "Separar as Palavras por Espaço" + vbCrLf + "Ex : [CANETA PLASTICA AZUL]" + vbCrLf + "ou   [AZUL PLASTICA CANETA]"
        Set .Font = ToolTipFont
    End With
    '********************************************
End Sub
Private Sub Tabela()
 '****************************************************************************************************************************
    AA = 0:      CpoPdr(AA) = "[Registro         ][C##########    ][ContLancamento.Registro         ][Registro    ]"
    AA = AA + 1: CpoPdr(AA) = "[Data             ][D##/##/####    ][ContLancamento.Data             ][Data        ]"
    AA = AA + 1: CpoPdr(AA) = "[Lote             ][C######        ][ContLancamento.Lote             ][Lote        ]"
    AA = AA + 1: CpoPdr(AA) = "[Vinculo          ][C#             ][ContLancamento.Vinculado        ][Vinculo     ]"
    AA = AA + 1: CpoPdr(AA) = "[Debite           ][C#####-#       ][ContLancamento.Debite           ][Debite      ]"
    AA = AA + 1: CpoPdr(AA) = "[DebiteConta      ][C###########   ][ContPlanoDeb.Classificacao      ][DebiteConta ]"
    AA = AA + 1: CpoPdr(AA) = "[Credite          ][C#####-#       ][ContLancamento.Credite          ][Credite     ]"
    AA = AA + 1: CpoPdr(AA) = "[CrediteConta     ][C###########   ][ContPlanoCre.Classificacao      ][CrediteConta]"
    AA = AA + 1: CpoPdr(AA) = "[Valor Lcto       ][N              ][ContLancamento.Valor            ][ValorLcto   ]"
    AA = AA + 1: CpoPdr(AA) = "[Sequencia        ][C######        ][ContLancamentoVinculo.Sequencia ][Sequencia   ]"
    AA = AA + 1: CpoPdr(AA) = "[Valor            ][N              ][ContLancamentoVinculo.Valor     ][Valor       ]"
    AA = AA + 1: CpoPdr(AA) = "[Tipo             ][C##            ][ContLancamentoVinculo.Tipo      ][Tipo        ]"
    AA = AA + 1: CpoPdr(AA) = "[Tipo Nome        ][L              ][ContLancamentoVinc.Nome         ][TipoNome    ]"
    AA = AA + 1: CpoPdr(AA) = "[Ref.Reg          ][C              ][ContLancamentoVinculo.RefReg    ][RefReg      ]"
    AA = AA + 1: CpoPdr(AA) = "[EmprReg          ][C##            ][ContLancamentoVinculo.EmprReg   ][EmprReg     ]"
    AA = AA + 1: CpoPdr(AA) = "[Documento        ][C              ][ContLancamentoVinculo.Documento ][Documento   ]"
    AA = AA + 1: CpoPdr(AA) = "[Ref.Cod          ][C              ][ContLancamentoVinculo.RefCod    ][RefCod      ]"
    AA = AA + 1: CpoPdr(AA) = "[Ref.Nom          ][C              ][ContLancamentoVinculo.RefNom    ][RefNom      ]"
    AA = AA + 1: CpoPdr(AA) = "[Ref.Cpf          ][C              ][ContLancamentoVinculo.RefCpf    ][RefCpf      ]"
    AA = AA + 1: CpoPdr(AA) = "[Ref.Aux          ][C              ][ContLancamentoVinculo.RefAux    ][RefAux      ]"
    AA = AA + 1: CpoPdr(AA) = "[Ref.Tipo         ][C              ][ContLancamentoVinculo.Documento ][RefTipo     ]"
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
    SqlFrom = SqlFrom + "ContLancamento, ContPlano ContPlanoDeb,ContPlano ContPlanoCre,ContLancamentoVinculo,ContLancamentoVinc" + Chr(13)
    SqlJoin = " WHERE ContLancamento.Empresa = ContPlanoDeb.Empresa " + Chr(13)
    SqlJoin = SqlJoin + "AND  ContLancamento.Empresa = ContPlanoCre.Empresa " + Chr(13)
    SqlJoin = SqlJoin + "AND  ContLancamento.Debite = ContPlanoDeb.Redutor " + Chr(13)
    SqlJoin = SqlJoin + "AND  ContLancamento.Credite = ContPlanoCre.Redutor " + Chr(13)
    SqlJoin = SqlJoin + "AND  ContLancamento.Registro = ContLancamentoVinculo.Registro " + Chr(13)
    SqlJoin = SqlJoin + "AND  ContLancamentoVinculo.Tipo = ContLancamentoVinc.Registro " + Chr(13)
    '****************************************************************************************************************************
    SqlJoin = SqlJoin + "AND  ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " " + Chr(13)
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then SqlJoin = SqlJoin + "AND  Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    If OptPeriodo(1).Value = True Then SqlJoin = SqlJoin + "AND  Data " + MSqlDatBt("01/01/" + Right(TblWorkEmp("Data"), 4), "31/12/" + Right(TblWorkEmp("Data"), 4)) + Chr(13)
    '****************************************************************************************************************************
    If InStr(UCase(SqlJoin), "WHERE") <> 0 Then
        SqlWhere = "AND" + Chr(13)
    Else
        SqlWhere = "WHERE" + Chr(13)
    End If
    SqlBase = SqlBase + SqlFrom + " " + SqlJoin
    SQL = TradutorPG(SQL): SqlSelecionado = SqlBase
End Sub
Private Sub OptPeriodo_Click(Index As Integer)
    Screen.MousePointer = vbHourglass
    Tabela
    LblOpcao = "Código"
    CmdFiltrar.Visible = True
    CmdOrdem.Visible = False
    CmdOrdemDes.Visible = False
    LblOrdem.Visible = False
    TxtParte = ""
    DispGrid
    CmdFiltrar_Click
    Screen.MousePointer = 0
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
    Set TblCadProduto = AbreTabela.SqlSELECT(SQL)
    TxtInicial = Trim(TblCadProduto(Mid(SelCpo, InStr(SelCpo, ".") + 1)))
    Set TblCadProduto = Nothing
    If Left(SelMas, 1) = "D" Then MascMsg$ = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
    '****************************************************************************************************************************
    SQL = "SELECT Max(" + SelCpo + ") AS " + Mid(SelCpo, InStr(SelCpo, ".") + 1) + " " + SqlFrom + " " + SqlJoin
    Set TblCadProduto = AbreTabela.SqlSELECT(SQL)
    TxtFinal = Trim(TblCadProduto(Mid(SelCpo, InStr(SelCpo, ".") + 1)))
    Set TblCadProduto = Nothing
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
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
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
    If Left(SelMas, 1) = "D" Then MascMsg$ = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
    TxtInicial.SelStart = 0
    TxtInicial.SelLength = Len(TxtInicial)
End Sub
Private Sub TxtInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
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
        Sendkeys "{TAB}"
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
            TxtInicial = MCalcDac(TxtInicial, True)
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
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFinal_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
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
            TxtFinal = MCalcDac(TxtFinal, True)
        End If
    End If
    If (Left(SelMas, 1) <> "D" And TxtFinal < TxtInicial) Then
        MsgBox UCase(SelCol + " inicial Maior que " + SelCol + " final"), vbInformation, "Atenção!!!"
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
        If TxtParte <> "" Then
            SQL = SQL + PSqlLike(SelCpo, TxtParte)
        End If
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
    SQL = TradutorPG(SQL): SqlSelecionado = SQL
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
    SQL = TradutorPG(SQL): SqlSelecionado = SQL
    Data1.RecordSource = SQL + " ORDER BY " + SelCpo
    Data1.Refresh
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
    If TxtInicial = "" And TxtFinal = "" Then
        DispGrid
    End If
    SQL = TradutorPG(SQL): SqlSelecionado = SqlBase
End Sub
Private Sub CmdExcluir_Click()
    SQL = "DELETE CadProduto WHERE Codigo = " + AspTip + DBGrid1.Columns(FocoCol) + AspTip
    SQL = SQL + " AND Cheque IS NULL AND FinanceiroOk IS NULL"
    AbreTabela.SqlSELECT (SQL)
    Data1.Refresh
End Sub
Private Sub CmdLancamento_Click()
    On Error Resume Next
    Unload FrmGridContLanctoVinc
    Unload FrmGridContLanctoCCusto
    FrmGridContLancamento.Show
End Sub
Private Sub CmdCCusto_Click()
    On Error Resume Next
    Unload FrmGridContLancamento
    Unload FrmGridContLanctoVinc
    FrmGridContLanctoCCusto.Show
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    If FocoPoint = False Then Exit Sub
    FocoPoint = False
    Foco = Transfer
    Foco.SetFocus
     ToolTip.Destroy
End Sub


