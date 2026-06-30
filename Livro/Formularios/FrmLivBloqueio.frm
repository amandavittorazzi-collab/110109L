VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form FrmLivBloqueio 
   Caption         =   "Bloquear/Desbloquear Manutenção de Registros"
   ClientHeight    =   6330
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11370
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmLivBloqueio.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6330
   ScaleWidth      =   11370
   Begin VB.Frame FraLog 
      Height          =   6255
      Left            =   11040
      TabIndex        =   14
      Top             =   5880
      Visible         =   0   'False
      Width           =   11175
      Begin MSAdodcLib.Adodc Data1 
         Height          =   330
         Left            =   4800
         Top             =   5760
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
         CommandType     =   8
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
         Caption         =   "Adodc1"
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
      Begin VB.Frame FraSel 
         Height          =   1065
         Left            =   6240
         TabIndex        =   17
         Top             =   4920
         Width           =   4785
         Begin VB.TextBox TxtDataInicial 
            Alignment       =   2  'Center
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   1440
            MaxLength       =   10
            TabIndex        =   18
            Top             =   300
            Width           =   1600
         End
         Begin VB.CommandButton CmdConsulta 
            Height          =   705
            Left            =   3240
            Picture         =   "FrmLivBloqueio.frx":08CA
            Style           =   1  'Graphical
            TabIndex        =   20
            ToolTipText     =   "Iniciar Pesquisa de Log"
            Top             =   240
            Width           =   705
         End
         Begin VB.CommandButton CmdEncerra 
            Height          =   720
            Left            =   3960
            Picture         =   "FrmLivBloqueio.frx":1194
            Style           =   1  'Graphical
            TabIndex        =   21
            ToolTipText     =   "Sair da consulta de Log"
            Top             =   240
            Width           =   660
         End
         Begin VB.TextBox TxtDataFinal 
            Alignment       =   2  'Center
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   1440
            MaxLength       =   10
            TabIndex        =   19
            Top             =   600
            Width           =   1600
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Período Inicial :"
            Height          =   195
            Left            =   75
            TabIndex        =   23
            Top             =   300
            Width           =   1110
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Período Final :"
            Height          =   195
            Left            =   75
            TabIndex        =   22
            Top             =   600
            Width           =   1035
         End
      End
      Begin MSDataGridLib.DataGrid DBGridLog 
         Height          =   4095
         Left            =   120
         TabIndex        =   16
         Top             =   720
         Width           =   10935
         _ExtentX        =   19288
         _ExtentY        =   7223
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
         ColumnCount     =   8
         BeginProperty Column00 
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
         BeginProperty Column01 
            DataField       =   "DataIni"
            Caption         =   "Data Inicio"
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
            DataField       =   "DataFin"
            Caption         =   "Data Fim "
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
            DataField       =   "DataFechamento"
            Caption         =   "Data Fechamento"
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
            DataField       =   "Hora"
            Caption         =   "Hora"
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
            DataField       =   "Usuario"
            Caption         =   "Usuario"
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
            DataField       =   "Maquina"
            Caption         =   "Máquina"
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
            DataField       =   "Ocorrencia"
            Caption         =   "Ocorrencia"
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
            EndProperty
            BeginProperty Column01 
            EndProperty
            BeginProperty Column02 
            EndProperty
            BeginProperty Column03 
            EndProperty
            BeginProperty Column04 
            EndProperty
            BeginProperty Column05 
            EndProperty
            BeginProperty Column06 
            EndProperty
            BeginProperty Column07 
            EndProperty
         EndProperty
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "OCORRÊNCIAS DE FECHAMENTO, BLOQUEIO E DESBLOQUEIO FISCAL"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   15
         Top             =   360
         Width           =   10935
      End
   End
   Begin Threed.SSCommand CmdLibera 
      Height          =   1035
      Left            =   5880
      TabIndex        =   12
      ToolTipText     =   "Desbloquear"
      Top             =   5160
      Width           =   1635
      _Version        =   65536
      _ExtentX        =   2884
      _ExtentY        =   1826
      _StockProps     =   78
      Picture         =   "FrmLivBloqueio.frx":149E
   End
   Begin VB.CommandButton CmdOK 
      Caption         =   "&OK"
      Height          =   1035
      Left            =   4200
      Picture         =   "FrmLivBloqueio.frx":1C34
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Bloquear"
      Top             =   5160
      Width           =   1635
   End
   Begin VB.CommandButton CmdCancel 
      Caption         =   "&Cancelar"
      Height          =   1035
      Left            =   9240
      Picture         =   "FrmLivBloqueio.frx":24FE
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Cancelar"
      Top             =   5160
      Width           =   1635
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6315
      Left            =   0
      TabIndex        =   0
      Top             =   120
      Width           =   11415
      Begin VB.CheckBox ChkBlq 
         Caption         =   "E – Entrada Mercadoria"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Index           =   3
         Left            =   4000
         TabIndex        =   4
         Top             =   3600
         Width           =   4485
      End
      Begin VB.CheckBox ChkBlq 
         Caption         =   "S – Saída Faturamento"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Index           =   1
         Left            =   4000
         TabIndex        =   3
         Top             =   3000
         Width           =   4485
      End
      Begin VB.CheckBox ChkBlq 
         Caption         =   "M – Movimento Estoque"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Index           =   0
         Left            =   4000
         TabIndex        =   2
         Top             =   2400
         Width           =   4485
      End
      Begin Threed.SSFrame FraData 
         Height          =   600
         Left            =   3390
         TabIndex        =   5
         Top             =   4170
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   1058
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
         Begin VB.TextBox TxtDatMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   7
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtDatMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   9
            Top             =   200
            Width           =   1400
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Período  :"
            Height          =   195
            Index           =   0
            Left            =   240
            TabIndex        =   6
            Top             =   210
            Width           =   705
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2700
            TabIndex        =   8
            Top             =   200
            Width           =   105
         End
      End
      Begin Threed.SSCommand CmdLog 
         Height          =   1035
         Left            =   7560
         TabIndex        =   13
         ToolTipText     =   "Pesquisa Logs de Ocorrencias do Sistema"
         Top             =   5040
         Width           =   1635
         _Version        =   65536
         _ExtentX        =   2884
         _ExtentY        =   1826
         _StockProps     =   78
         Picture         =   "FrmLivBloqueio.frx":2DC8
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1935
         Left            =   450
         Picture         =   "FrmLivBloqueio.frx":354E
         Stretch         =   -1  'True
         Top             =   600
         Width           =   2055
      End
      Begin VB.Label LblMsn 
         Alignment       =   2  'Center
         Caption         =   "LblMsn"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1965
         Left            =   2880
         TabIndex        =   1
         Top             =   390
         Width           =   7935
      End
   End
End
Attribute VB_Name = "FrmLivBloqueio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    DoEvents
    '**************** DATA DE REFERENCIA ***********************
    TxtDatMin = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    TxtDatMax = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    '*******************************************************
    Mensagem
    '*******************************************************
    TxtDatMin.SetFocus
End Sub
Private Sub Mensagem()
    LblMsn = MMsn("Esta Rotina Bloqueia a Manutenção de Registros Impossibilitando exclusões e alterações", 3)
    LblMsn = LblMsn + vbCrLf
    LblMsn = LblMsn + MMsn("Serão Bloqueado os registro de " + TxtDatMin + " a " + TxtDatMax, 3)
    LblMsn = UCase(LblMsn)
End Sub
'Private Sub ChkBlq_Click(Index As Integer)
'    '*******************************************************
'    If Index = 0 And ChkBlq(Index).Value = 1 Then
'        SQL = " SELECT COUNT(*) FROM " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
'        SQL = SQL + " WHERE DataInicial <= " + MsqlDat(TxtDatMin) + Chr(13)
'        SQL = SQL + " AND   DataFinal >= " + MsqlDat(TxtDatMin) + Chr(13)
'        SQL = SQL + " AND   Modulo = " + MSqlStr("M")
'        SQL = SQL + " AND   Tipo = " + MSqlStr("Fis")
'        SQL = SQL + " AND   Loja = " + MSqlNum(TblWorkEmp("Empresa")) + Chr(13)
'        SQL = SQL + " AND   Bloqueio_Linner = 'X'" + Chr(13)
'        Set TblCons = AbreTabela.SqlSELECT(SQL)
'        If TblCons(0) <> 0 Then
'            Me.Hide
'            MsgBox "Já Existe Fechamento !!!", , Me.Caption
'            Me.Show
'            ChkBlq(Index).Value = 0
'            Set TblCons = Nothing
'            Exit Sub
'        End If
'        Set TblCons = Nothing
'    End If
'    '*******************************************************
'    '*******************************************************
'    If Index = 1 And ChkBlq(Index).Value = 1 Then
'        SQL = " SELECT COUNT(*) FROM " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
'        SQL = SQL + " WHERE DataInicial <= " + MsqlDat(TxtDatMin) + Chr(13)
'        SQL = SQL + " AND   DataFinal >= " + MsqlDat(TxtDatMin) + Chr(13)
'        SQL = SQL + " AND   Modulo = " + MSqlStr("S")
'        SQL = SQL + " AND   Tipo = " + MSqlStr("Fis")
'        SQL = SQL + " AND   Loja = " + MSqlNum(TblWorkEmp("Empresa")) + Chr(13)
'        SQL = SQL + " AND   Bloqueio_linner = 'X'" + Chr(13)
'        Set TblCons = AbreTabela.SqlSELECT(SQL)
'        If TblCons(0) <> 0 Then
'            Me.Hide
'            MsgBox "Já Existe Fechamento !!!", , Me.Caption
'            Me.Show
'            ChkBlq(Index).Value = 0
'            Set TblCons = Nothing
'            Exit Sub
'        End If
'        Set TblCons = Nothing
'    End If
'    '*******************************************************
'    '*******************************************************
'    If Index = 3 And ChkBlq(Index).Value = 1 Then
'        SQL = " SELECT COUNT(*) FROM " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
'        SQL = SQL + " WHERE DataInicial <= " + MsqlDat(TxtDatMin) + Chr(13)
'        SQL = SQL + " AND   DataFinal >= " + MsqlDat(TxtDatMin) + Chr(13)
'        SQL = SQL + " AND   Modulo = " + MSqlStr("E")
'        SQL = SQL + " AND   Tipo = " + MSqlStr("Fis")
'        SQL = SQL + " AND   Loja = " + MSqlNum(TblWorkEmp("Empresa")) + Chr(13)
'        SQL = SQL + " AND   Bloqueio_Linner = 'X'" + Chr(13)
'        Set TblCons = AbreTabela.SqlSELECT(SQL)
'        If TblCons(0) <> 0 Then
'            Me.Hide
'            MsgBox "Já Existe Fechamento !!!", , Me.Caption
'            Me.Show
'            ChkBlq(Index).Value = 0
'            Set TblCons = Nothing
'            Exit Sub
'        End If
'        Set TblCons = Nothing
'    End If
'    '*******************************************************
'End Sub
Private Sub CmdLog_Click()
    FraLog.Visible = True
    FraLog.Left = 120
    FraLog.Top = 120
    TxtDataInicial.SetFocus
End Sub
Private Sub CmdEncerra_Click()
    FraLog.Visible = False
    CmdCancel.SetFocus
    Set DBGridLog.DataSource = Nothing
    TxtDataInicial = ""
    TxtDataFinal = ""
End Sub
Private Sub CmdConsulta_Click()
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    Data1.ConnectionString = "Provider=OraOLEDB.Oracle.1;Password=" + SenhaOracle + ";Persist Security Info=True;User ID=" + UsuarioOracle + ";Data Source=" + ServicoOracle
    SQL = "SELECT Empresa," + Chr(13)
    SQL = SQL + " DataIni," + Chr(13)
    SQL = SQL + " DataFin," + Chr(13)
    SQL = SQL + " TO_CHAR(Data, 'DD/MM/YYYY') AS DataFechamento," + Chr(13)
    SQL = SQL + " Hora," + Chr(13)
    SQL = SQL + " Usuario," + Chr(13)
    SQL = SQL + " Maquina," + Chr(13)
    SQL = SQL + " Ocorrencia" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " Ocor_LivBloqueio" + Chr(13)
    SQL = SQL + " WHERE DataIni BETWEEN " + MsqlDat(TxtDataInicial) + " AND " + MsqlDat(TxtDataFinal) + Chr(13)
    SQL = SQL + " AND DataFin BETWEEN " + MsqlDat(TxtDataInicial) + " AND " + MsqlDat(TxtDataFinal) + Chr(13)
    Data1.RecordSource = SQL
    '*************************************************************************************************************************************
    Set DBGridLog.DataSource = Data1
    DBGridLog.Refresh
    '*************************************************************************************************************************************
End Sub
Private Sub TxtDataFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataFinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataFinal_LostFocus()
    MensStatusBar ""
    If Len(TxtDataFinal) <> 0 Then
        TxtDataFinal = MFormat(TxtDataFinal, "##/##/####")
        'GridLogs.Clear
        'GridLogs.Rows = 2
    End If
    TxtDataFinal.BackColor = &H80000005
End Sub
Private Sub TxtDataInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataInicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataInicial_LostFocus()
    MensStatusBar ""
    If Len(TxtDataInicial) <> 0 Then
        TxtDataInicial = MFormat(TxtDataInicial, "##/##/####")
        'GridLogs.Clear
        'GridLogs.Rows = 2
    End If
    TxtDataInicial.BackColor = &H80000005
End Sub
Private Sub TxtDatMin_GotFocus()
    TxtDatMin.SelStart = 0
    TxtDatMin.SelLength = Len(TxtDatMin)
End Sub
Private Sub TxtDatMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtDatMin_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtDatMin: Mascara: TxtDatMin = MascRet
    Mensagem
End Sub
Private Sub TxtDatMax_GotFocus()
    TxtDatMax.SelStart = 0
    TxtDatMax.SelLength = Len(TxtDatMax)
End Sub
Private Sub TxtDatMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtDatMax_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtDatMax: Mascara: TxtDatMax = MascRet
    Mensagem
End Sub
Private Sub CmdOk_Click()
    If ChkBlq(0).Value = 0 And ChkBlq(1).Value = 0 And ChkBlq(3).Value = 0 Then
        Me.Hide
        MsgBox "Selecione um tipo !!!", , Me.Caption
        Me.Show
        Exit Sub
    End If
    If (TxtDatMin <> MDataPri(TxtDatMin) Or TxtDatMax <> MDataUlt(TxtDatMax)) Then
        MsgBox "O fechamento só é permitido para, período inicial primeiro dia do mês e período final ultimo dia do mês.", vbInformation, "Atenção !!!"
        TxtDatMin.SetFocus
        Exit Sub
    End If
    '***************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    'INICIO FECHAMENTO TABELA SUPERUS
    If ChkBlq(0).Value = 1 Then
        SQL = "SELECT " + CaminhoSistemaTerceiros + ".Fechamento_Fiscal_Contabil_Seq.NEXTVAL FROM Dual" + Link
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Chave = TblCons(0)
        Set TblCons = Nothing
        '*******************************************************
        SQL = " DELETE " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
        SQL = SQL + " WHERE DataInicial = " + MsqlDat(TxtDatMin) + Chr(13)
        SQL = SQL + " AND   DataFinal = " + MsqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND   Modulo = " + MSqlStr("M") + Chr(13)
        SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
        SQL = SQL + " AND   Loja = " + MSqlNum(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Bloqueio_Linner = " + MSqlStr("X") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        SQL = " INSERT INTO " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
        SQL = SQL + " (Chave, DataInicial, DataFinal, Tipo, Usuario, Loja, Data, Modulo, Bloqueio_Linner) VALUES (" + Chr(13)
        SQL = SQL + MSqlNum(Chave) + "," + Chr(13)
        SQL = SQL + MsqlDat(TxtDatMin) + "," + Chr(13)
        SQL = SQL + MsqlDat(TxtDatMax) + "," + Chr(13)
        SQL = SQL + MSqlStr("Fis") + "," + Chr(13)
        SQL = SQL + MSqlNum(9999999) + "," + Chr(13)
        SQL = SQL + MSqlNum(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)
        SQL = SQL + MSqlStr("M") + "," + Chr(13)
        SQL = SQL + MSqlStr("X") + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        SQL = " INSERT INTO Ocor_LivBloqueio" + Chr(13)
        SQL = SQL + " (Data, DataIni,DataFin,Empresa,Hora,Usuario,Maquina,MesAno,Ocorrencia)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + " SYSDATE," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMin) + "," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMax) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(CStr(Time)) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioOracle) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioMachine) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Format(TxtDatMin, "MMYYYY")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr("FECHAMENTO FISCAL, MOVIMENTO ESTOQUE PERIODO: " + Format(TxtDatMin, "DD/MM/YYYY") + " A " + Format(TxtDatMax, "DD/MM/YYYY") + " EMPRESA: " + TblWorkEmp("Empresa")) + ")"
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
    End If
    If ChkBlq(1).Value = 1 Then
        SQL = "SELECT " + CaminhoSistemaTerceiros + ".Fechamento_Fiscal_Contabil_Seq.NEXTVAL FROM Dual" + Link
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Chave = TblCons(0)
        Set TblCons = Nothing
        '*******************************************************
        SQL = " DELETE " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
        SQL = SQL + " WHERE DataInicial = " + MsqlDat(TxtDatMin) + Chr(13)
        SQL = SQL + " AND   DataFinal = " + MsqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND   Modulo = " + MSqlStr("S")
        SQL = SQL + " AND   Tipo = " + MSqlStr("Fis")
        SQL = SQL + " AND   Loja = " + MSqlNum(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Bloqueio_Linner = " + MSqlStr("X") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        SQL = " INSERT INTO " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
        SQL = SQL + " (Chave, DataInicial, DataFinal, Tipo, Usuario, Loja, Data, Modulo, Bloqueio_Linner) VALUES (" + Chr(13)
        SQL = SQL + MSqlNum(Chave) + "," + Chr(13)
        SQL = SQL + MsqlDat(TxtDatMin) + "," + Chr(13)
        SQL = SQL + MsqlDat(TxtDatMax) + "," + Chr(13)
        SQL = SQL + MSqlStr("Fis") + "," + Chr(13)
        SQL = SQL + MSqlNum(9999999) + "," + Chr(13)
        SQL = SQL + MSqlNum(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)
        SQL = SQL + MSqlStr("S") + "," + Chr(13)
        SQL = SQL + MSqlStr("X") + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        SQL = " INSERT INTO Ocor_LivBloqueio" + Chr(13)
        SQL = SQL + " (Data, DataIni,DataFin,Empresa,Hora,Usuario,Maquina,MesAno,Ocorrencia)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + " SYSDATE," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMin) + "," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMax) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(CStr(Time)) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioOracle) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioMachine) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Format(TxtDatMin, "MMYYYY")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr("FECHAMENTO FISCAL, SAÍDA FATURAMENTO PERIODO: " + Format(TxtDatMin, "DD/MM/YYYY") + " A " + Format(TxtDatMax, "DD/MM/YYYY") + " EMPRESA: " + TblWorkEmp("Empresa")) + ")"
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
    End If
    If ChkBlq(3).Value = 1 Then
        SQL = "SELECT " + CaminhoSistemaTerceiros + ".Fechamento_Fiscal_Contabil_Seq.NEXTVAL FROM Dual" + Link
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Chave = TblCons(0)
        Set TblCons = Nothing
        '*******************************************************
        SQL = " DELETE " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
        SQL = SQL + " WHERE DataInicial = " + MsqlDat(TxtDatMin) + Chr(13)
        SQL = SQL + " AND   DataFinal = " + MsqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND   Modulo = " + MSqlStr("E")
        SQL = SQL + " AND   Tipo = " + MSqlStr("Fis")
        SQL = SQL + " AND   Loja = " + MSqlNum(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Bloqueio_Linner = " + MSqlStr("X") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        SQL = " INSERT INTO " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
        SQL = SQL + " (Chave, DataInicial, DataFinal, Tipo, Usuario, Loja, Data, Modulo, Bloqueio_Linner) VALUES (" + Chr(13)
        SQL = SQL + MSqlNum(Chave) + "," + Chr(13)
        SQL = SQL + MsqlDat(TxtDatMin) + "," + Chr(13)
        SQL = SQL + MsqlDat(TxtDatMax) + "," + Chr(13)
        SQL = SQL + MSqlStr("Fis") + "," + Chr(13)
        SQL = SQL + MSqlNum(9999999) + "," + Chr(13)
        SQL = SQL + MSqlNum(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)
        SQL = SQL + MSqlStr("E") + "," + Chr(13)
        SQL = SQL + MSqlStr("X") + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        SQL = " INSERT INTO Ocor_LivBloqueio" + Chr(13)
        SQL = SQL + " (Data, DataIni,DataFin,Empresa,Hora,Usuario,Maquina,MesAno,Ocorrencia)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + " SYSDATE," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMin) + "," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMax) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(CStr(Time)) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioOracle) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioMachine) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Format(TxtDatMin, "MMYYYY")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr("FECHAMENTO FISCAL, ENTRADA MERCADORIA PERIODO: " + Format(TxtDatMin, "DD/MM/YYYY") + " A " + Format(TxtDatMax, "DD/MM/YYYY") + " EMPRESA: " + TblWorkEmp("Empresa")) + ")"
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
    End If
    'FIM FECHAMENTO TABELA SUPERUS
    'INICIO FECHAMENTO TABELA LINNER
     If ChkBlq(3).Value = 1 Then
        SQL = "UPDATE EstGems SET " + Chr(13)
        SQL = SQL + " BloqueioFinal = " + MSqlStr("X") + Chr(13)
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " BloqueioFinal IS NULL" + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        SQL = " INSERT INTO Ocor_LivBloqueio" + Chr(13)
        SQL = SQL + " (Data, DataIni,DataFin,Empresa,Hora,Usuario,Maquina,MesAno,Ocorrencia)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + " SYSDATE," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMin) + "," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMax) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(CStr(Time)) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioOracle) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioMachine) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Format(TxtDatMin, "MMYYYY")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr("BLOQUEIO DAS MOVIMENTAÇÕES DE ENTRADA PERIODO: " + Format(TxtDatMin, "DD/MM/YYYY") + " A " + Format(TxtDatMax, "DD/MM/YYYY") + " EMPRESA: " + TblWorkEmp("Empresa")) + ")"
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
    End If
    If ChkBlq(1).Value = 1 Then
        SQL = "UPDATE VendaPedido SET " + Chr(13)
        SQL = SQL + " BloqueioFinal = " + MSqlStr("X") + Chr(13)
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " DataPedido BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " BloqueioFinal IS NULL" + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        SQL = " INSERT INTO Ocor_LivBloqueio" + Chr(13)
        SQL = SQL + " (Data, DataIni,DataFin,Empresa,Hora,Usuario,Maquina,MesAno,Ocorrencia)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + " SYSDATE," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMin) + "," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMax) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(CStr(Time)) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioOracle) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioMachine) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Format(TxtDatMin, "MMYYYY")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr("BLOQUEIO DAS MOVIMENTAÇÕES DE FATURAMENTO PERIODO: " + Format(TxtDatMin, "DD/MM/YYYY") + " A " + Format(TxtDatMax, "DD/MM/YYYY") + " EMPRESA: " + TblWorkEmp("Empresa")) + ")"
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
    End If
    If ChkBlq(1).Value = 1 Then
        SQL = "UPDATE VendaEcf SET " + Chr(13)
        SQL = SQL + " BloqueioFinal = " + MSqlStr("X") + Chr(13)
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " BloqueioFinal IS NULL" + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        SQL = " INSERT INTO Ocor_LivBloqueio" + Chr(13)
        SQL = SQL + " (Data, DataIni,DataFin,Empresa,Hora,Usuario,Maquina,MesAno,Ocorrencia)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + " SYSDATE," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMin) + "," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMax) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(CStr(Time)) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioOracle) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioMachine) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Format(TxtDatMin, "MMYYYY")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr("BLOQUEIO DAS MOVIMENTAÇÕES DE ECF PERIODO: " + Format(TxtDatMin, "DD/MM/YYYY") + " A " + Format(TxtDatMax, "DD/MM/YYYY") + " EMPRESA: " + TblWorkEmp("Empresa")) + ")"
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
    End If
    'FIM FECHAMENTO TABELA LINNER
    Me.Hide
    MsgBox "Bloqueado com sucesso !!!", , Me.Caption
    Unload Me
    Screen.MousePointer = 0
End Sub

Private Sub CmdLibera_Click()
    If ChkBlq(0).Value = 0 And ChkBlq(1).Value = 0 And ChkBlq(3).Value = 0 Then
        Me.Hide
        MsgBox "Selecione um tipo !!!", , Me.Caption
        Me.Show
        Exit Sub
    End If
    If (TxtDatMin <> MDataPri(TxtDatMin) Or TxtDatMax <> MDataUlt(TxtDatMax)) Then
        MsgBox "O Desbloqueio só é permitido para, período inicial primeiro dia do mês e período final ultimo dia do mês.", vbInformation, "Atenção !!!"
        TxtDatMin.SetFocus
        Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    If ChkBlq(3).Value = 1 Then
        '*******************************************************
        SQL = " DELETE " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
        SQL = SQL + " WHERE DataInicial = " + MsqlDat(TxtDatMin) + Chr(13)
        SQL = SQL + " AND   DataFinal = " + MsqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND   Modulo = " + MSqlStr("E")
        SQL = SQL + " AND   Tipo = " + MSqlStr("Fis")
        SQL = SQL + " AND   Loja = " + MSqlNum(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Bloqueio_Linner = " + MSqlStr("X") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        SQL = " INSERT INTO Ocor_LivBloqueio" + Chr(13)
        SQL = SQL + " (Data, DataIni,DataFin,Empresa,Hora,Usuario,Maquina,MesAno,Ocorrencia)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + " SYSDATE," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMin) + "," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMax) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(CStr(Time)) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioOracle) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioMachine) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Format(TxtDatMin, "MMYYYY")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr("DESBLOQUEIO DO FECHAMENTO FISCAL, ENTRADA MERCADORIA PERIODO: " + Format(TxtDatMin, "DD/MM/YYYY") + " A " + Format(TxtDatMax, "DD/MM/YYYY") + " EMPRESA: " + TblWorkEmp("Empresa")) + ")"
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        SQL = "UPDATE EstGems SET " + Chr(13)
        SQL = SQL + " BloqueioFinal = NULL" + Chr(13)
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " BloqueioFinal IS NOT NULL" + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        SQL = " INSERT INTO Ocor_LivBloqueio" + Chr(13)
        SQL = SQL + " (Data, DataIni,DataFin,Empresa,Hora,Usuario,Maquina,MesAno,Ocorrencia)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + " SYSDATE," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMin) + "," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMax) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(CStr(Time)) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioOracle) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioMachine) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Format(TxtDatMin, "MMYYYY")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr("DESBLOQUEIO DAS MOVIMENTAÇÕES DE ENTRADA PERIODO: " + Format(TxtDatMin, "DD/MM/YYYY") + " A " + Format(TxtDatMax, "DD/MM/YYYY") + " EMPRESA: " + TblWorkEmp("Empresa")) + ")"
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
    End If
    If ChkBlq(1).Value = 1 Then
        '*******************************************************
        SQL = " DELETE " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
        SQL = SQL + " WHERE DataInicial = " + MsqlDat(TxtDatMin) + Chr(13)
        SQL = SQL + " AND   DataFinal = " + MsqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND   Modulo = " + MSqlStr("S") + Chr(13)
        SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
        SQL = SQL + " AND   Loja = " + MSqlNum(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Bloqueio_Linner = " + MSqlStr("X") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        SQL = " INSERT INTO Ocor_LivBloqueio" + Chr(13)
        SQL = SQL + " (Data, DataIni,DataFin,Empresa,Hora,Usuario,Maquina,MesAno,Ocorrencia)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + " SYSDATE," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMin) + "," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMax) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(CStr(Time)) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioOracle) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioMachine) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Format(TxtDatMin, "MMYYYY")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr("DESBLOQUEIO DO FECHAMENTO FISCAL, SAÍDA FATURAMENTO PERIODO: " + Format(TxtDatMin, "DD/MM/YYYY") + " A " + Format(TxtDatMax, "DD/MM/YYYY") + " EMPRESA: " + TblWorkEmp("Empresa")) + ")"
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        SQL = "UPDATE VendaPedido SET " + Chr(13)
        SQL = SQL + " BloqueioFinal = NULL" + Chr(13)
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " DataPedido BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " BloqueioFinal IS NOT NULL" + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        SQL = " INSERT INTO Ocor_LivBloqueio" + Chr(13)
        SQL = SQL + " (Data, DataIni,DataFin,Empresa,Hora,Usuario,Maquina,MesAno,Ocorrencia)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + " SYSDATE," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMin) + "," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMax) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(CStr(Time)) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioOracle) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioMachine) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Format(TxtDatMin, "MMYYYY")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr("DESBLOQUEIO DAS MOVIMENTAÇÕES DE FATURAMENTO PERIODO: " + Format(TxtDatMin, "DD/MM/YYYY") + " A " + Format(TxtDatMax, "DD/MM/YYYY") + " EMPRESA: " + TblWorkEmp("Empresa")) + ")"
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
    End If
    If ChkBlq(1).Value = 1 Then
        '*******************************************************
        SQL = " DELETE " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
        SQL = SQL + " WHERE DataInicial = " + MsqlDat(TxtDatMin) + Chr(13)
        SQL = SQL + " AND   DataFinal = " + MsqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND   Modulo = " + MSqlStr("S") + Chr(13)
        SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
        SQL = SQL + " AND   Loja = " + MSqlNum(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Bloqueio_Linner = " + MSqlStr("X") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        SQL = "UPDATE VendaEcf SET " + Chr(13)
        SQL = SQL + " BloqueioFinal = NULL " + Chr(13)
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " BloqueioFinal IS NOT NULL" + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        SQL = " INSERT INTO Ocor_LivBloqueio" + Chr(13)
        SQL = SQL + " (Data, DataIni,DataFin,Empresa,Hora,Usuario,Maquina,MesAno,Ocorrencia)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + " SYSDATE," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMin) + "," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMax) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(CStr(Time)) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioOracle) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioMachine) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Format(TxtDatMin, "MMYYYY")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr("DESBLOQUEIO DAS MOVIMENTAÇÕES DE ECF PERIODO: " + Format(TxtDatMin, "DD/MM/YYYY") + " A " + Format(TxtDatMax, "DD/MM/YYYY") + " EMPRESA: " + TblWorkEmp("Empresa")) + ")"
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
    End If
    If ChkBlq(0).Value = 1 Then
        '*******************************************************
        SQL = " DELETE " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
        SQL = SQL + " WHERE DataInicial = " + MsqlDat(TxtDatMin) + Chr(13)
        SQL = SQL + " AND   DataFinal = " + MsqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND   Modulo = " + MSqlStr("M") + Chr(13)
        SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
        SQL = SQL + " AND   Loja = " + MSqlNum(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Bloqueio_Linner = " + MSqlStr("X") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        SQL = " INSERT INTO Ocor_LivBloqueio" + Chr(13)
        SQL = SQL + " (Data, DataIni,DataFin,Empresa,Hora,Usuario,Maquina,MesAno,Ocorrencia)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + " SYSDATE," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMin) + "," + Chr(13)
        SQL = SQL + " " + MsqlDat(TxtDatMax) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(CStr(Time)) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioOracle) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioMachine) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Format(TxtDatMin, "MMYYYY")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr("DESBLOQUEIO DO FECHAMENTO FISCAL, MOVIMENTO ESTOQUE PERIODO: " + Format(TxtDatMin, "DD/MM/YYYY") + " A " + Format(TxtDatMax, "DD/MM/YYYY") + " EMPRESA: " + TblWorkEmp("Empresa")) + ")"
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
    End If
    Me.Hide
    MsgBox "Desbloqueado AS movimentações com sucesso !!!", , Me.Caption
    Unload Me
    Screen.MousePointer = 0
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

