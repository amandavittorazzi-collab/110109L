VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form FrmGridCadProduto 
   Caption         =   "Consulta do Cadastro de Produtos"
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
   Icon            =   "FrmGridCadProduto.frx":0000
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
         Weight          =   400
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
         Weight          =   400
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
      Bindings        =   "FrmGridCadProduto.frx":030A
      Height          =   5055
      Left            =   30
      TabIndex        =   10
      Top             =   30
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   8916
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      Enabled         =   -1  'True
      ColumnHeaders   =   -1  'True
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
      ColumnCount     =   11
      BeginProperty Column00 
         DataField       =   "Codigo"
         Caption         =   "Codigo"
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
         DataField       =   "Especie"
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
      BeginProperty Column03 
         DataField       =   "Setor"
         Caption         =   "Setor"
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
         DataField       =   "Grupo"
         Caption         =   "Grupo"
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
      BeginProperty Column05 
         DataField       =   "Nome"
         Caption         =   "Nome"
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
      BeginProperty Column06 
         DataField       =   "Especificacao"
         Caption         =   "Especif"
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
         DataField       =   "Referencia"
         Caption         =   "Referência"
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
      BeginProperty Column08 
         DataField       =   "Unidade"
         Caption         =   "Un"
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
      BeginProperty Column09 
         DataField       =   "Ean13"
         Caption         =   "Ean"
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
         DataField       =   "Ean"
         Caption         =   "Ean"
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
            ColumnWidth     =   750,047
         EndProperty
         BeginProperty Column01 
            Alignment       =   2
            ColumnWidth     =   374,74
         EndProperty
         BeginProperty Column02 
            Alignment       =   2
            ColumnWidth     =   824,882
         EndProperty
         BeginProperty Column03 
            Alignment       =   2
            ColumnWidth     =   524,976
         EndProperty
         BeginProperty Column04 
            Alignment       =   2
            ColumnWidth     =   524,976
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   6494,74
         EndProperty
         BeginProperty Column06 
            Alignment       =   2
            ColumnWidth     =   615,118
         EndProperty
         BeginProperty Column07 
            Alignment       =   2
            ColumnWidth     =   1335,118
         EndProperty
         BeginProperty Column08 
            Alignment       =   2
            ColumnWidth     =   299,906
         EndProperty
         BeginProperty Column09 
            Alignment       =   2
         EndProperty
         BeginProperty Column10 
            Alignment       =   2
         EndProperty
      EndProperty
   End
   Begin VB.TextBox TxtInicial 
      Alignment       =   2  'Center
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
      Picture         =   "FrmGridCadProduto.frx":031E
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
      Picture         =   "FrmGridCadProduto.frx":08B8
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
      Picture         =   "FrmGridCadProduto.frx":0E52
   End
   Begin Threed.SSCommand CmdSair 
      Height          =   825
      Left            =   11040
      TabIndex        =   11
      ToolTipText     =   "FECHAR E SAIR"
      Top             =   5520
      Width           =   450
      _Version        =   65536
      _ExtentX        =   803
      _ExtentY        =   1455
      _StockProps     =   78
      Caption         =   "Sair"
      BevelWidth      =   1
      Picture         =   "FrmGridCadProduto.frx":13EC
   End
   Begin Threed.SSCommand CmdImprimir 
      Height          =   825
      Left            =   10560
      TabIndex        =   12
      ToolTipText     =   "Gerar Arquivo Texto"
      Top             =   5520
      Width           =   450
      _Version        =   65536
      _ExtentX        =   803
      _ExtentY        =   1446
      _StockProps     =   78
      Caption         =   "Impr"
      BevelWidth      =   1
      Picture         =   "FrmGridCadProduto.frx":1706
   End
   Begin Threed.SSOption OptGeral 
      Height          =   195
      Left            =   2460
      TabIndex        =   13
      Top             =   5190
      Width           =   855
      _Version        =   65536
      _ExtentX        =   1508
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
   Begin Threed.SSOption OptDesativo 
      Height          =   195
      Left            =   1260
      TabIndex        =   14
      Top             =   5190
      Width           =   1125
      _Version        =   65536
      _ExtentX        =   1984
      _ExtentY        =   344
      _StockProps     =   78
      Caption         =   "INATIVOS"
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
   Begin Threed.SSOption OptAtivo 
      Height          =   195
      Left            =   90
      TabIndex        =   15
      Top             =   5190
      Width           =   1035
      _Version        =   65536
      _ExtentX        =   1826
      _ExtentY        =   344
      _StockProps     =   78
      Caption         =   "ATIVOS"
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
   Begin VB.Label LblMens 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   255
      Left            =   3360
      TabIndex        =   16
      Top             =   5160
      Width           =   8025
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
Attribute VB_Name = "FrmGridCadProduto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CpoDes(15) As String
Dim CpoMas(15) As String
Dim CpoPdr(15) As String
Dim CpoTab(15) As String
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
'****************************************************************************************************************************
Dim WithEvents TblGrid  As Recordset
Attribute TblGrid.VB_VarHelpID = -1
'*********************************************************************************************************************************
Dim TblCadProduto As Recordset
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private ToolTip As cTooltip
Dim Setor As String
'*********************************************************************************************************************************
Private Sub Form_Load()
   '****************************************************************************************************************************
   Set TblGrid = New Recordset
   '****************************************************************************************************************************
    ServerOk = "OK"
    Setor = Transfer
    Tabela
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    LblOpcao = "Nome"
    CmdFiltrar.Visible = True
    CmdOrdem.Visible = False
    CmdOrdemDes.Visible = False
    LblOrdem.Visible = False
    TxtParte = ""
    DispGrid
    ToolMensagem
End Sub
Private Sub ToolMensagem()
    '********************************************* TOOLTIPMULTIPLAS LINHAS ******************************************************
    Dim ToolTipFont As New StdFont
    'ToolTipFont.Name = "Courier New"
    ToolTipFont.Name = "Arial"
    ToolTipFont.Size = 8
    Set ToolTip = New cTooltip
    With ToolTip
        .Create Me.hwnd
        .MaxWidth = 600       ' IN Pixels
        .VisibleTime = 10000  ' IN Milliseconds, 2000 = 2 seconds
        .DelayTime = 500      ' IN Milliseconds
        .AddControl TxtParte, "Digite palavra completa ou abreviada" + vbCrLf + "com ponto em qualquer ordem ..." + vbCrLf + "Separar AS palavras por virgula para" + vbCrLf + "(E) ou por ponto e virgula para (OU)" + vbCrLf + "Ex : [CANETA,PLASTICA;AZUL]" + vbCrLf + "ou   [AZUL;PLASTICA CANETA]"
        Set .Font = ToolTipFont
    End With
    '****************************************************************************************************************************
End Sub
Private Sub Tabela()
    '****************************************************************************************************************************
    '                          [Descrição]     [Mascara]        [Tabela.Campo]       [CampoGrid]
    '****************************************************************************************************************************
    AA = 0:      CpoPdr(AA) = "[Codigo        ][C#####-#       ][CadProduto.Codigo          ][Codigo        ]"
    AA = AA + 1: CpoPdr(AA) = "[Espécie       ][C#             ][CadProduto.Especie         ][Especie       ]"
    AA = AA + 1: CpoPdr(AA) = "[Classe        ][C#####         ][CadProduto.Classe          ][Classe        ]"
    AA = AA + 1: CpoPdr(AA) = "[Setor         ][C##            ][CadProduto.Setor           ][Setor         ]"
    AA = AA + 1: CpoPdr(AA) = "[Grupo         ][C#####         ][CadProduto.Grupo           ][Grupo         ]"
    AA = AA + 1: CpoPdr(AA) = "[Nome          ][L              ][CadProduto.NomeComplementar][Nome          ]"
    AA = AA + 1: CpoPdr(AA) = "[Especificação ][L              ][CadProduto.Especificacao   ][Especificacao ]"
    AA = AA + 1: CpoPdr(AA) = "[Referência    ][L              ][CadProduto.Referencia      ][Referencia    ]"
    AA = AA + 1: CpoPdr(AA) = "[Unidade       ][C              ][CadProduto.Unidade         ][Unidade       ]"
    AA = AA + 1: CpoPdr(AA) = "[Ean           ][C############# ][CadProduto.Ean13           ][Ean13         ]"
    AA = AA + 1: CpoPdr(AA) = "[Ean           ][C############# ][CadProduto.Ean             ][Ean           ]"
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
        SqlBase = SqlBase + " " + CpoTab(A) + " AS " + CpoGrd
        If AA <> A Then SqlBase = SqlBase + "," Else SqlBase = SqlBase + " "
        If InStr(SqlFrom, Tabels) = 0 And A = 0 Then SqlFrom = SqlFrom + Tabels
        If InStr(SqlFrom, Tabels) = 0 And A <> 0 Then SqlFrom = SqlFrom + ", " + Tabels
    Next A
    '****************************************************************************************************************************
    SqlJoin = " WHERE "
    If UCase(Setor) = UCase("CEASA") Then SqlJoin = SqlJoin + " AND CadProduto.Setor IN (SELECT Setor FROM SicSocCeasa)"
    If UCase(Setor) = UCase("PRODUTO") Then SqlJoin = SqlJoin + " AND CadProduto.Setor IN (SELECT Codigo FROM CadProdutoSetor WHERE Servico IS NULL)"
    If UCase(Setor) = UCase("SERVICO") Then SqlJoin = SqlJoin + " AND CadProduto.Setor IN (SELECT Codigo FROM CadProdutoSetor WHERE Servico IS NOT NULL)"
    If UCase(Left(Setor, 5)) = UCase("ALMOX") Then
        SqlJoin = SqlJoin + " AND CadProduto.Classe IN (SELECT Classe FROM CompraVincClasseItem "
        If Len(Setor) = 5 Then
            SqlJoin = SqlJoin + " WHERE Usuario = " + MSqlStr(UsuarioOracle) + ")"
        Else
            SqlJoin = SqlJoin + " WHERE Usuario = " + MSqlStr(Mid(Setor, 21)) + ")"
        End If
    End If
    '****************************************************************************************************************************
    If UCase(Left(Setor, 3)) = UCase("MIX") Then
        SqlJoin = SqlJoin + " AND CadProduto.Codigo IN (SELECT Codigo FROM CadProdutoMix WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Mix = " + MSqlStr("X") + ")"
    End If
    '****************************************************************************************************************************
    If UCase(Left(Setor, 5)) = UCase("SETOR") Then SqlJoin = SqlJoin + " AND CadProduto.Setor = " + MSqlStr(Right(Setor, 2))
    SqlJoin = Replace(SqlJoin, "WHERE  AND", "WHERE")
    If SqlJoin = " WHERE " Then SqlJoin = ""
    Setor = ""
    '****************************************************************************************************************************
    If InStr(UCase(SqlJoin), "WHERE") <> 0 Then
        SqlWhere = "AND"
    Else
        SqlWhere = "WHERE"
    End If
    SqlBase = SqlBase + " " + SqlFrom + " " + SqlJoin
    SQL = TradutorPG(SQL): SQL = TradutorPG(SqlBase): SqlSelecionado = SqlBase
    DBGrid1.Col = 5
End Sub
Private Sub OptAtivo_Click(Value As Integer)
    DispGrid
End Sub
Private Sub OptDesativo_Click(Value As Integer)
    DispGrid
End Sub
Private Sub OptGeral_Click(Value As Integer)
    DispGrid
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
    SQL = " SELECT Min(" + SelCpo + ") AS " + Mid(SelCpo, InStr(SelCpo, ".") + 1) + " " + SqlFrom + " " + SqlJoin
    If InStr(UCase(SQL), UCase("WHERE")) <> 0 Then
        Sqt = " AND "
    Else
        Sqt = " WHERE "
    End If
    If OptAtivo.Value = True Then SQL = SQL + Sqt + " CadProduto.Ativo = " + MSqlStr("X")
    If OptDesativo.Value = True Then SQL = SQL + Sqt + " CadProduto.Ativo IS NULL "
    Set TblCadProduto = AbreTabela.SqlSELECT(SQL)
    TxtInicial = Trim(TblCadProduto(Mid(SelCpo, InStr(SelCpo, ".") + 1)))
    Set TblCadProduto = Nothing
    If Left(SelMas, 1) = "D" Then MascMsg = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
    '****************************************************************************************************************************
    SQL = " SELECT Max(" + SelCpo + ") AS " + Mid(SelCpo, InStr(SelCpo, ".") + 1) + " " + SqlFrom + " " + SqlJoin
    If InStr(UCase(SQL), UCase("WHERE")) <> 0 Then
        Sqt = " AND "
    Else
        Sqt = " WHERE "
    End If
    If OptAtivo.Value = True Then SQL = SQL + Sqt + " CadProduto.Ativo = " + MSqlStr("X")
    If OptDesativo.Value = True Then SQL = SQL + Sqt + " CadProduto.Ativo IS NULL "
    Set TblCadProduto = AbreTabela.SqlSELECT(SQL)
    TxtFinal = Trim(TblCadProduto(Mid(SelCpo, InStr(SelCpo, ".") + 1)))
    Set TblCadProduto = Nothing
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
        If SelMas = "L" Then Exit Sub
        MascTip = Mid(SelMas, 2, Len(SelMas) - 1)
        If (Left(SelMas, 1) = "C" Or Left(SelMas, 1) = "D") And Len(SelMas) > 1 Then
            If Right(SelMas, 2) = "-D" Then
                If Left(Right(TxtInicial, 2), 1) = "-" Then TxtInicial = Left(TxtInicial, Len(TxtInicial) - 2)
                MascTip = Mid(SelMas, 2, Len(SelMas) - 3)
            End If
            MascMsg = "Nao": MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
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
    LblMens = "CLICK NO CÓDIGO PARA APARECER A DESCRIÇÃO"
    On Error Resume Next
    DataGrid.ToolTipText = "TRANSFERIR  [Enter ou Esc]    FILTRO DINÂMICO [Marcar e Clique Duplo]"
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        CmdFiltrar_Click
        Exit Sub
    End If
End Sub
Private Sub CmdFiltrar_Click()
    If TxtParte.Visible = True And TxtParte = "" Then TxtParte.SetFocus: Exit Sub
    If TxtInicial.Visible = True And TxtInicial = "" Then TxtInicial.SetFocus: Exit Sub
    If TxtFinal.Visible = True And TxtFinal = "" Then TxtFinal.SetFocus: Exit Sub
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
    SQL = TradutorPG(SQL): SQL = TradutorPG(SQL): SqlSelecionado = SQL
    If OptAtivo.Value = True Then SQL = SQL + " AND CadProduto.Ativo = " + MSqlStr("X")
    If OptDesativo.Value = True Then SQL = SQL + " AND CadProduto.Ativo IS NULL "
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
    LblMens = "CLICK NO CÓDIGO PARA APARECER A DESCRIÇÃO"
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
Private Sub DBGrid1_Click()
    On Error Resume Next
    If DBGrid1.Col < 0 Then Exit Sub
    Cpo = MSqlStr(DBGrid1.Columns(DBGrid1.Col))
    If DBGrid1.Col = 1 Then
        SQL = " SELECT Codigo,Nome FROM CadProdutoEspecie WHERE Codigo = " + Cpo
        Set TblConsAux = AbreTabela.SqlSELECT(SQL)
        LblMens = "ESPÉCIE:" + TblConsAux("Codigo") + " - " + TblConsAux("Nome")
        Set TblConsAux = Nothing
    End If
    If DBGrid1.Col = 2 Then
        SQL = " SELECT Codigo,Nome FROM CadProdutoClasse WHERE Codigo = " + Cpo
        Set TblConsAux = AbreTabela.SqlSELECT(SQL)
        LblMens = "CLASSE:" + TblConsAux("Codigo") + " - " + TblConsAux("Nome")
        Set TblConsAux = Nothing
    End If
    If DBGrid1.Col = 3 Then
        SQL = " SELECT Codigo,Nome FROM CadProdutoSetor WHERE Codigo = " + Cpo
        Set TblConsAux = AbreTabela.SqlSELECT(SQL)
        LblMens = "SETOR:" + TblConsAux("Codigo") + " - " + TblConsAux("Nome")
        Set TblConsAux = Nothing
    End If
    If DBGrid1.Col = 6 Then
        SQL = " SELECT Codigo,Nome FROM CadProdutoEspecificacao WHERE Codigo = " + Cpo
        Set TblConsAux = AbreTabela.SqlSELECT(SQL)
        LblMens = "ESPECIFICAÇÃO:" + TblConsAux("Codigo") + " - " + TblConsAux("Nome")
        Set TblConsAux = Nothing
    End If
    DoEvents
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
    SQL = TradutorPG(SQL): SQL = TradutorPG(SQL): SqlSelecionado = SQL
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
    Transfer = MFormat(DBGrid1.Columns(FocoCol), "#####-#")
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
    SQL = TradutorPG(SQL): SQL = TradutorPG(SqlBase): SqlSelecionado = SqlBase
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
Private Sub CmdImprimir_Click()
    Dim Campo As String
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '********************************************* GRAVANDO ARQUIVO TEXTO *******************************************************
    '****************************************************************************************************************************
    Open "C:\Linner\Grid.TXT" For Output As #1
    '****************************************************************************************************************************
    On Error GoTo 1000
    For A = 0 To 99
        Alinhamento = DBGrid1.Columns(A).Alignment
        MaxCol = A
    Next A
1000
    Resume 1500
1500
    On Error GoTo 0
    For A = 0 To MaxCol
        Alinhamento = DBGrid1.Columns(A).Alignment
        Titulo = UCase(DBGrid1.Columns(A).DataField)
        Tamanho = Fix(DBGrid1.Columns(A).Width / 70) + 2
        If Tamanho > 2 Then
            If Tamanho < Len(Titulo) Then Tamanho = Len(Titulo) + 2
            If Alinhamento = 0 Then Titulo = Left(Titulo + Space(Tamanho), Tamanho)
            If Alinhamento = 1 Then Titulo = Right(Titulo + Space(Tamanho), Tamanho)
            If Alinhamento = 2 Then Titulo = MCenterSt(Titulo, Tamanho)
            Print #1, Titulo;
        End If
    Next A
    Print #1,
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Campo = ""
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            For A = 0 To MaxCol
                Alinhamento = DBGrid1.Columns(A).Alignment
                Titulo = DBGrid1.Columns(A).DataField
                If Not (IsNull(TblCons(A))) Then
                    Campo = TblCons(A)
                Else
                    Campo = ""
                End If
                Tamanho = Fix(DBGrid1.Columns(A).Width / 70) + 2
                If Tamanho > 2 Then
                    If Tamanho < Len(Titulo) Then Tamanho = Len(Titulo) + 2
                    If Alinhamento = 0 Then Titulo = Left(Campo + Space(Tamanho), Tamanho)
                    If Alinhamento = 1 Then Titulo = Right(Campo + Space(Tamanho), Tamanho)
                    If Alinhamento = 2 Then Titulo = MCenterSt(Campo, Tamanho)
                    Print #1, Titulo;
                End If
            Next A
            Print #1,
            TblCons.MoveNext
        Wend
        Close #1
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
    RetVal = Shell("Notepad C:\Linner\Grid.TXT", vbMaximizedFocus)
End Sub
Private Sub CmdExcluir_Click()
    SQL = " DELETE CadProduto WHERE Registro = " + MSqlStr(DBGrid1.Columns(FocoCol))
    SQL = SQL + " AND Cheque IS NULL AND FinanceiroOk IS NULL"
    AbreTabela.SqlSELECT (SQL)
   '****************************************************************************************************************************
   SQL = SQL + " ORDER BY " + SelCpo
   GridRefresh
   '****************************************************************************************************************************
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Transfer = MFormat(Transfer, "#####-#")
    ServerOk = ""
    If FocoPoint = False Then Exit Sub
    FocoPoint = False
    Foco = Transfer
    Foco.SetFocus
    ToolTip.Destroy
End Sub

