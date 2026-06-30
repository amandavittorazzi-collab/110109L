VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmGridCepPadrao 
   Caption         =   "Consulta de Ceps Padrão  e Cidades"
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
   Icon            =   "FrmGridCepPadrao.frx":0000
   LinkTopic       =   "Form7"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin MSComctlLib.ImageList ImlOpcoes 
      Left            =   10350
      Top             =   2880
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   6
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmGridCepPadrao.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmGridCepPadrao.frx":08A6
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmGridCepPadrao.frx":0E42
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmGridCepPadrao.frx":13DE
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmGridCepPadrao.frx":197A
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmGridCepPadrao.frx":1F16
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   60
      Top             =   6060
      Width           =   11355
      _ExtentX        =   20029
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
      BackColor       =   -2147483643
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
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   1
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
         NumButtons      =   8
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
            Key             =   "CmdClassCres"
            Object.ToolTipText     =   "Classificação crescente"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
            Key             =   "CmdClassDesc"
            Object.ToolTipText     =   "Classificação decrescente"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
            Key             =   "CmdFiltSel"
            Object.ToolTipText     =   "Filtrar por seleção"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdFiltForm"
            Object.ToolTipText     =   "Filtrar por formulário"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
            Key             =   "CmdAplicar"
            Object.ToolTipText     =   "Aplicar filtro"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   6
         EndProperty
      EndProperty
   End
   Begin VB.Frame FraOpcoes 
      Height          =   1875
      Left            =   90
      TabIndex        =   2
      Top             =   420
      Visible         =   0   'False
      Width           =   11355
      Begin VB.ComboBox CmbUF 
         Height          =   315
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   1380
         Width           =   850
      End
      Begin VB.ComboBox CmbBairro 
         Height          =   315
         Left            =   5820
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   1080
         Width           =   850
      End
      Begin VB.ComboBox CmbEndereco 
         Height          =   315
         Left            =   8520
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   780
         Width           =   850
      End
      Begin VB.ComboBox CmbNome 
         Height          =   315
         Left            =   6360
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   480
         Width           =   850
      End
      Begin VB.TextBox TxtUf 
         Height          =   285
         Left            =   1350
         MaxLength       =   2
         TabIndex        =   15
         Top             =   1410
         Width           =   375
      End
      Begin VB.TextBox TxtBairro 
         Height          =   285
         Left            =   1350
         MaxLength       =   40
         TabIndex        =   12
         Top             =   1110
         Width           =   4373
      End
      Begin VB.TextBox TxtEndereco 
         Height          =   285
         Left            =   1350
         MaxLength       =   65
         TabIndex        =   9
         Top             =   810
         Width           =   7048
      End
      Begin VB.TextBox TxtNome 
         Height          =   285
         Left            =   1350
         MaxLength       =   45
         TabIndex        =   6
         Top             =   510
         Width           =   4908
      End
      Begin VB.TextBox TxtCodigo 
         Height          =   285
         Left            =   1350
         MaxLength       =   8
         TabIndex        =   4
         Top             =   180
         Width           =   949
      End
      Begin VB.Label LblUf 
         AutoSize        =   -1  'True
         Caption         =   "&UF :"
         Height          =   195
         Left            =   180
         TabIndex        =   14
         Top             =   1410
         Width           =   300
      End
      Begin VB.Label LblBairro 
         AutoSize        =   -1  'True
         Caption         =   "&Bairro :"
         Height          =   195
         Left            =   180
         TabIndex        =   11
         Top             =   1110
         Width           =   495
      End
      Begin VB.Label LblEndereco 
         AutoSize        =   -1  'True
         Caption         =   "En&dereço :"
         Height          =   195
         Left            =   180
         TabIndex        =   8
         Top             =   810
         Width           =   780
      End
      Begin VB.Label LblNome 
         AutoSize        =   -1  'True
         Caption         =   "&Cidade:"
         Height          =   195
         Left            =   180
         TabIndex        =   5
         Top             =   510
         Width           =   540
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "C&ep :"
         Height          =   195
         Left            =   180
         TabIndex        =   3
         Top             =   210
         Width           =   375
      End
   End
   Begin MSDataGridLib.DataGrid DBGrid1 
      Bindings        =   "FrmGridCepPadrao.frx":2232
      Height          =   5535
      Left            =   90
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      _ExtentX        =   20029
      _ExtentY        =   9763
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      AllowDelete     =   -1  'True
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
      ColumnCount     =   9
      BeginProperty Column00 
         DataField       =   "Codigo"
         Caption         =   "CEP"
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
         DataField       =   "Nome"
         Caption         =   "Cidade"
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
         DataField       =   "Uf"
         Caption         =   "Uf"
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
         DataField       =   "Endereco"
         Caption         =   "Endereco"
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
         DataField       =   "Complemento"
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
      BeginProperty Column05 
         DataField       =   "Bairro"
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
      BeginProperty Column06 
         DataField       =   "BairroFin"
         Caption         =   "BairroFinal"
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
         DataField       =   "Cidade"
         Caption         =   "Cidade"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column08 
         DataField       =   "CEP"
         Caption         =   "CEP"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            Alignment       =   2
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3000,189
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   285,165
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   3764,977
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   2505,26
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   3000,189
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   3000,189
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   3000,189
         EndProperty
         BeginProperty Column08 
            Alignment       =   2
            ColumnWidth     =   1005,165
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "FrmGridCepPadrao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Tipo As String
Dim Coluna As String
Dim Campo As String
Dim TabDis(15) As String
Dim TabArq(15) As String
Dim TabTipo(15) As String
Private Sub Tabela()
    'TIPOS
    ' C - CARACTER
    ' L - LIKE
    ' D - DATA
    ' N - NUMERO
    '**********************************************************
    '************************  CABECALHO **********************
    '**********************************************************
    TabDis(0) = "Codigo":              TabTipo(0) = "C########"
    TabDis(1) = "Nome":                TabTipo(1) = "L"
    TabDis(2) = "UF":                  TabTipo(2) = "C"
    TabDis(3) = "Endereco":            TabTipo(3) = "L"
    TabDis(4) = "Complemento":         TabTipo(4) = "L"
    TabDis(5) = "Bairro":              TabTipo(5) = "L"
    TabDis(6) = "BairroFin":           TabTipo(6) = "L"
    TabDis(7) = "Cidade":              TabTipo(7) = "L"
    TabDis(8) = "Cep":                 TabTipo(8) = "C########"
    '**********************************************************
    '************************  TABELA *************************
    '**********************************************************
    For A = 0 To 15: TabArq(A) = TabDis(A): Next A
    '**********************************************************
End Sub
Private Sub DispGrid()
    On Error Resume Next
    If DBGrid1.SelEndCol < 0 Then
        Coluna = TabDis(DBGrid1.Col)
        Campo = TabArq(DBGrid1.Col)
        Tipo = TabTipo(DBGrid1.Col)
    Else
        Coluna = TabDis(DBGrid1.SelEndCol)
        Campo = TabArq(DBGrid1.SelEndCol)
        Tipo = TabTipo(DBGrid1.SelEndCol)
    End If
    LblOpcao = Coluna
End Sub
Private Sub Gerar_SQL()
    SQL = ""
    If MVal(TxtCodigo) <> 0 Then
        If Len(TxtCodigo) < 8 Then
            SQL = SQL + " CepPadrao.Codigo Like " + AspTip + TxtCodigo + "%" + AspTip
        Else
            SQL = SQL + " CepPadrao.Codigo = " + MSqlStr(TxtCodigo)
        End If
    End If
    If Len(Trim(TxtNome)) <> 0 Then
        If CmbNome <> "Parte" Then SQL = SQL + " AND   CepPadrao.Nome " + " " + CmbNome + AspTip + TxtNome + AspTip
        If CmbNome = "Parte" Then
            SQL = SQL + " AND   CepPadrao.Nome Like " + AspTip + "%" + TxtNome + "%" + AspTip
        End If
    End If
    If Len(Trim(TxtEndereco)) <> 0 Then
        If CmbEndereco <> "Parte" Then SQL = SQL + " AND   CepPadrao.Endereco " + " " + CmbEndereco + AspTip + TxtEndereco + AspTip
        If CmbEndereco = "Parte" Then
            SQL = SQL + " AND   CepPadrao.Endereco Like " + AspTip + "%" + TxtEndereco + "%" + AspTip
        End If
    End If
    If Len(Trim(TxtBairro)) <> 0 Then
        If CmbBairro <> "Parte" Then
            SQL = SQL + " AND "
            SQL = SQL + " (CepPadrao.Bairro " + " " + CmbBairro + AspTip + TxtBairro + AspTip
            SQL = SQL + " OR "
            SQL = SQL + " CepPadraoFin.Bairro " + " " + CmbBairroFin + AspTip + TxtBairro + AspTip + ")"
        End If
        If CmbBairro = "Parte" Then
            SQL = SQL + " AND "
            SQL = SQL + " (CepPadrao.Bairro Like " + AspTip + "%" + TxtBairro + "%" + AspTip
            SQL = SQL + " OR "
            SQL = SQL + " CepPadrao.BairroFin Like " + AspTip + "%" + TxtBairro + "%" + AspTip + ")"
        End If
    End If
    If Len(Trim(TxtUf)) <> 0 Then
        If CmbUF <> "Parte" Then SQL = SQL + " AND   CepPadrao.UF " + CmbUF + " " + AspTip + TxtUf + AspTip
        If CmbUF = "Parte" Then
            SQL = SQL + " AND   CepPadrao.UF Like " + AspTip + "%" + TxtUf + "%" + AspTip
        End If
    End If
    If Left(SQL, 4) = " AND" Then SQL = Mid(SQL, 5)
    SQL = " SELECT Codigo, Nome ,Endereco, Bairro, BairroFin, Uf, Complemento ,Nome AS  Cidade, Codigo AS  Cep FROM CepPadrao WHERE " + SQL
End Sub
Private Sub CmbNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub CmbEndereco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub CmbBairro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub CmbUf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    If KeyAscii = 13 Then KeyAscii = 27
    If KeyAscii = 27 Then
        Transfer$ = DBGrid1.Columns(0)
        Unload Me
    End If
End Sub
Private Sub Form_Load()
    '****************************************************************************************************************************
    Set TblGrid = New Recordset
    '****************************************************************************************************************************
    Tabela
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    With CmbNome
        .AddItem "=": .AddItem "Parte": .AddItem ">": .AddItem "<": .AddItem ">=": .AddItem "<=": .AddItem "<>": .ListIndex = 0
    End With
    With CmbEndereco
        .AddItem "Parte": .AddItem "=": .AddItem ">": .AddItem "<": .AddItem ">=": .AddItem "<=": .AddItem "<>": .ListIndex = 0
    End With
    With CmbBairro
        .AddItem "Parte": .AddItem "=": .AddItem ">": .AddItem "<": .AddItem ">=": .AddItem "<=": .AddItem "<>": .ListIndex = 0
    End With
    With CmbUF
        .AddItem "=": .AddItem "Parte": .AddItem ">": .AddItem "<": .AddItem ">=": .AddItem "<=": .AddItem "<>": .ListIndex = 0
    End With
    Me.Show: DoEvents
End Sub
Private Sub Limpa_Campos()
    TxtCodigo = ""
    TxtNome = ""
    TxtEndereco = ""
    TxtBairro = ""
    TxtUf = ""
End Sub
Private Sub Desativa_Botao()
    TlbOpcoes.Buttons(1).Enabled = False
    TlbOpcoes.Buttons(2).Enabled = False
    TlbOpcoes.Buttons(4).Enabled = False
    TlbOpcoes.Buttons(5).Enabled = True
    TlbOpcoes.Buttons(6).Enabled = False
    TlbOpcoes.Buttons(8).Enabled = True
    FraOpcoes.Visible = False
    DBGrid1.Enabled = True
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    On Error GoTo 1000
    If Button.Key = "CmdFiltForm" Then
        Desativa_Botao
        FraOpcoes.Visible = True
        DBGrid1.Enabled = False
        TxtCodigo.SetFocus
        TlbOpcoes.Buttons(5).Enabled = False
        TlbOpcoes.Buttons(6).Enabled = True
    End If
    If Button.Key = "CmdFiltSel" Then
        Screen.MousePointer = vbHourglass
        DispGrid
        If Campo = "Nome" Then TxtNome = DBGrid1: CmbNome = "="
        If Campo = "Endereco" Then TxtEndereco = DBGrid1: CmbEndereco = "="
        If Campo = "Bairro" Then TxtBairro = DBGrid1: CmbBairro = "="
        If Campo = "UF" Then TxtUf = DBGrid1: CmbUF = "="
        Gerar_SQL
        '****************************************************************************************************************************
        SQL = SQL + " ORDER BY " + SelCpo
        Grid.Refresh
        '****************************************************************************************************************************
    End If
    If Button.Key = "CmdAplicar" Then
        If TxtCodigo = "" And TxtNome = "" And TxtEndereco = "" And TxtBairro = "" And TxtUf = "" Then Exit Sub
        Screen.MousePointer = vbHourglass
        Gerar_SQL
        '****************************************************************************************************************************
        SQL = SQL + " ORDER BY " + SelCpo
        Grid.Refresh
        '****************************************************************************************************************************
        FraOpcoes.Visible = False
        DBGrid1.Enabled = True
        TlbOpcoes.Buttons(1).Enabled = True
        TlbOpcoes.Buttons(2).Enabled = True
        TlbOpcoes.Buttons(4).Enabled = True
        TlbOpcoes.Buttons(5).Enabled = True
        TlbOpcoes.Buttons(6).Enabled = False
        TlbOpcoes.Buttons(8).Enabled = True
        FraOpcoes.Visible = False
        Screen.MousePointer = 0
        DBGrid1.Col = 0
        DBGrid1.SetFocus
        SQL = " SELECT COUNT(*) FROM (" + SQL + ")"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) = 0 Then TlbOpcoes.Buttons(4).Enabled = False
        Set TblCons = Nothing
    End If
    If Button.Key = "CmdClassCres" Then
        Screen.MousePointer = vbHourglass
        DispGrid
        '****************************************************************************************************************************
        SQL = SQL + " ORDER BY " + SelCpo
        Grid.Refresh
        '****************************************************************************************************************************
    End If
    If Button.Key = "CmdClassDesc" Then
        Screen.MousePointer = vbHourglass
        DispGrid
        '****************************************************************************************************************************
        SQL = SQL + " ORDER BY " + SelCpo
        Grid.Refresh
        '****************************************************************************************************************************
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
1000
    Screen.MousePointer = 0
End Sub
Private Sub TxtCodigo_GotFocus()
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
    Exit Sub
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Desativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCodigo_LostFocus()
    'TxtCodigo= left(TxtCodigo+ "00000000", 8)
    'MascTip = "########": MascCpo = TxtCodigo: Mascara: TxtCodigo= MascRet
End Sub
Private Sub TxtNome_GotFocus()
    TxtNome.SelStart = 0
    TxtNome.SelLength = Len(TxtNome)
End Sub
Private Sub TxtNome_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Desativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub TxtEndereco_GotFocus()
    TxtEndereco.SelStart = 0
    TxtEndereco.SelLength = Len(TxtEndereco)
End Sub
Private Sub TxtEndereco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEndereco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Desativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub TxtBairro_GotFocus()
    TxtBairro.SelStart = 0
    TxtBairro.SelLength = Len(TxtBairro)
End Sub
Private Sub TxtBairro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBairro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Desativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub TxtUf_GotFocus()
    TxtUf.SelStart = 0
    TxtUf.SelLength = Len(TxtUf)
End Sub
Private Sub TxtUF_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtUF_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Desativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    If FocoPoint = False Then Exit Sub
    FocoPoint = False
    Foco = Transfer$
    Foco.SetFocus
End Sub
