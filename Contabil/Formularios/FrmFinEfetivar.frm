VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmFinEfetivar 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Efetivação da Movimentação Financeira"
   ClientHeight    =   6405
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11505
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmFinEfetivar.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   ShowInTaskbar   =   0   'False
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   11445
      _Version        =   65536
      _ExtentX        =   20188
      _ExtentY        =   11192
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
      Begin VB.CheckBox ChkTodos 
         Caption         =   "Check1"
         Height          =   210
         Left            =   1290
         TabIndex        =   2
         ToolTipText     =   "Marcar e Desmarcar Todos"
         Top             =   990
         Width           =   160
      End
      Begin VB.ListBox ListaBanco 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3180
         Left            =   1230
         Style           =   1  'Checkbox
         TabIndex        =   4
         Top             =   1230
         Width           =   5000
      End
      Begin VB.CommandButton CmdEfetivar 
         Height          =   1000
         Left            =   300
         Picture         =   "FrmFinEfetivar.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Efetivar"
         Top             =   5200
         Width           =   3000
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   1000
         Left            =   8010
         Picture         =   "FrmFinEfetivar.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Sair"
         Top             =   5200
         Width           =   3000
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   1000
         Left            =   4020
         Picture         =   "FrmFinEfetivar.frx":0EDE
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Visualisar"
         Top             =   5200
         Width           =   3000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10980
         Top             =   150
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
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   300
         Top             =   4740
         Visible         =   0   'False
         Width           =   10695
         _ExtentX        =   18865
         _ExtentY        =   450
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "FrmFinEfetivar.frx":17A8
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.Label Label1 
         BackColor       =   &H8000000D&
         Caption         =   "          BANCO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1230
         TabIndex        =   3
         Top             =   975
         Width           =   5000
      End
      Begin VB.Image Image1 
         Height          =   3915
         Left            =   7980
         Picture         =   "FrmFinEfetivar.frx":17C4
         Stretch         =   -1  'True
         Top             =   330
         Width           =   2940
      End
      Begin VB.Label LblMensagem 
         Alignment       =   2  'Center
         Caption         =   "ESTA ROTINA EFETIVA OS MOVIMENTOS PARA OS SALDOS BANCARIO E CONTAS FINANCEIRAS EM 01/01/2001"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   615
         Left            =   180
         TabIndex        =   1
         Top             =   240
         Width           =   7605
      End
   End
End
Attribute VB_Name = "FrmFinEfetivar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim SqlWhere As String
Dim SQLOrdem As String
Dim DataEfetivar As String
Private Sub Form_Load()
    ServerOk = "OK"
    On Error Resume Next
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show: DoEvents
    LblMensagem.Caption = UCase("Esta rotina efetiva os movimentos para os saldos bancário e contas financeiras até " + CStr(Format(TblWorkEmp("Data"), "DD/MM/YYYY")))
    Termometro.Visible = False
    If TabelaExiste("FinMovimentoEfetivar") Then
        SQL = " SELECT DataEfetivar FROM FinMovimentoEfetivar"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        DataEfetivar = TblCons(0)
        Set TblCons = Nothing
    Else
        '************************************************************************************************************************
        SQL = " CREATE TABLE " + CaminhoOracle + "." + UCase("FinMovimentoEfetivar") + Chr(13)
        SQL = SQL + "(DataEfetivar  VARCHAR2(1))" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "CREATE PUBLIC SYNONYM " + UCase("FinMovimentoEfetivar") + " FOR " + CaminhoOracle + "." + UCase("FinMovimentoEfetivar")
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Me.Hide
1000
        DataEfetivar = UCase(InputBox("1 - DATA LANÇAMENTO" + Chr(13) + "2 - DATA DE EFETIVAÇÃO" + Chr(13) + "3 - DATA CONCILIAÇÃO" + Chr(13) + Chr(13) + "CODIGO PARA O TIPO DE DATA DOS SALDOS ?", "ATENÇÃO ! ! !", "", MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
        '************************************************************************************************************************
        If Not (DataEfetivar = "1" Or DataEfetivar = "2" Or DataEfetivar = "3") Then GoTo 1000
        SQL = "INSERT INTO FinMovimentoEfetivar (DataEfetivar) VALUES (" + MSqlStr(DataEfetivar) + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Me.Show: DoEvents
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If DataEfetivar = "1" Then DataEfetivar = "Data"
    If DataEfetivar = "2" Then DataEfetivar = "Efetivar"
    If DataEfetivar = "3" Then DataEfetivar = "Conciliado"
    '****************************************************************************************************************************
    CarregaBancos
End Sub
Private Sub CarregaBancos()
    Screen.MousePointer = vbHourglass
    ListaBanco.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Nome FROM CadBanco  " + Chr(13)
    SQL = SQL + Vinculo_GrupoEmpresa("WHERE", "Empresa", "Financeiro", TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
          ListaBanco.AddItem (TblCons("Codigo") + "-" + TblCons("Nome"))
          TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub ChkTodos_Click()
    If ChkTodos.Value = 0 Then
        For A = 0 To ListaBanco.ListCount - 1
            ListaBanco.Selected(A) = False
        Next A
    Else
        For A = 0 To ListaBanco.ListCount - 1
            ListaBanco.Selected(A) = True
        Next A
    End If
    ListaBanco.TopIndex = 0
    ListaBanco.ListIndex = -1
End Sub
Private Sub CmdEfetivar_Click()
    Dim DataBase As Date
    Dim DataSaldo As Date
    Dim DataInicial As Date
    Dim Debito As Double
    Dim Credito As Double
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    CmdImpCancel.Enabled = False
    '****************************************************************************************************************************
    Termometro.Visible = True
    '****************************************************************************************************************************
    SQL = " SELECT Count(*) FROM CadBanco"
    SQL = SQL + PLstSel("W", ListaBanco, 3, "L", True, "Codigo") + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = (TblCons(0) * 22 + 25) * 1.1
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    DataAnaliseFinal = Format(CDate(Date) + 5, "DD/MM/YYYY")
    '****************************************************************************************************************************
    SQL = " SELECT Codigo FROM CadBanco" + Chr(13)
    SQL = SQL + PLstSel("W", ListaBanco, 3, "L", True, "Codigo") + Chr(13)
    SQL = SQL + "  ORDER BY Codigo"
    Set TblBanco = AbreTabela.SqlSELECT(SQL)
    '************************************************************************************************************************
    Termometro.Value = Termometro.Value + 5
    '************************************************************************************************************************
    TblBanco.MoveFirst
    While Not (TblBanco.EOF)
        Banco = TblBanco("Codigo")
        '************************************************************************************************************************
        SQL = " SELECT MIN(" + DataEfetivar + ") AS  Data  FROM FinMovimento " + Chr(13)
        SQL = SQL + " WHERE OkEfetivado IS NULL" + Chr(13)
        SQL = SQL + " AND   Efetivar > " + MSqlDat(CDate(TblWorkEmp("Data")) - 60) + Chr(13)
        SQL = SQL + " AND   Banco = " + MSqlStr(Banco)
        '************************************************************************************************************************
        Set TblData = AbreTabela.SqlSELECT(SQL)
        If Not (IsNull(TblData("Data"))) Then
            DataInicial = TblData("Data")
        Else
            SQL = " SELECT MAX(" + DataEfetivar + ") AS  Data  FROM FinMovimento " + Chr(13)
            Set TblData = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblData("Data"))) Then
                DataInicial = TblData("Data")
            Else
                DataInicial = TblWorkEmp("Data")
            End If
        End If
        Set TblData = Nothing
        If DataInicial > TblWorkEmp("Data") Then
            DataInicial = TblWorkEmp("Data")
        End If
        DataBase = CDate(DataInicial)
        '************************************************************************************************************************
        Me.Caption = "Zerando Saldo dos Bancos"
        '************************************************************************************************************************
        SQL = " DELETE FinSaldo" + Chr(13)
        SQL = SQL + " WHERE  Data > =" + MSqlDat(DataBase)
        SQL = SQL + " AND " + "Banco = " + MSqlStr(Banco) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Termometro.Value = Termometro.Value + 1
        '************************************************************************************************************************
        SQL = " SELECT MAX(Data) AS Data FROM FinSaldo WHERE Banco = " + MSqlStr(Banco)
        Set TblFinSaldo = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblFinSaldo("Data")) Then
           Set TblFinSaldo = Nothing
           SQL = " SELECT MIN(" + DataEfetivar + ") AS Data FROM FinMovimento WHERE Banco = " + MSqlStr(Banco)
           Set TblFinSaldo = AbreTabela.SqlSELECT(SQL)
        End If
        '************************************************************************************************************************
        If IsNull(TblFinSaldo("Data")) Then
           DataSaldo = TblWorkEmp("Data")
        Else
           DataSaldo = TblFinSaldo("Data")
        End If
        '************************************************************************************************************************
        If CDate(DataSaldo) > CDate(DataBase) Then
            DataSaldo = DataBase
        End If
        Set TblFinSaldo = Nothing
        '************************************************************************************************************************
        Termometro.Value = Termometro.Value + 1
        '************************************************************************************************************************
1000
        '************************************************************************************************************************
        Me.Caption = "Ajustando Saldo dos Banco  :  " + Banco + "  " + CStr(DataSaldo): DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Sum(Valor) AS  Valor  FROM FinMovimento " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " " + DataEfetivar + " =" + MSqlDat(DataSaldo)
        SQL = SQL + " AND " + "Banco = " + MSqlStr(Banco) + Chr(13)
        SQL = SQL + " AND " + "DC = " + MSqlStr("D") + Chr(13)
        Set TblResumo = AbreTabela.SqlSELECT(SQL)
        If Not (IsNull(TblResumo("Valor"))) Then
            Debito = TblResumo("Valor")
        Else
            Debito = 0
        End If
        Set TblResumo = Nothing
        '************************************************************************************************************************
        SQL = " SELECT Sum(Valor) AS  Valor  FROM FinMovimento " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " " + DataEfetivar + " =" + MSqlDat(DataSaldo)
        SQL = SQL + " AND " + "Banco = " + MSqlStr(Banco) + Chr(13)
        SQL = SQL + " AND " + "DC = " + MSqlStr("C") + Chr(13)
        '************************************************************************************************************************
        Set TblResumo = AbreTabela.SqlSELECT(SQL)
        If Not (IsNull(TblResumo("Valor"))) Then
            Credito = TblResumo("Valor")
        Else
            Credito = 0
        End If
        Set TblResumo = Nothing
        '************************************************************************************************************************
        SQL = " SELECT Atual FROM FinSaldo" + Chr(13)
        SQL = SQL + " WHERE Banco = " + MSqlStr(Banco) + Chr(13)
        SQL = SQL + " AND   Data =" + MSqlDat(CDate(DataSaldo) - 1)
        Set TblFinSaldo = AbreTabela.SqlSELECT(SQL)
        If TblFinSaldo.EOF Then
            Saldo = 0
        Else
            Saldo = TblFinSaldo("Atual")
        End If
        Set TblFinSaldo = Nothing
        '************************************************************************************************************************
        SQL = " SELECT  * FROM FinSaldo" + Chr(13)
        SQL = SQL + " WHERE Banco = " + MSqlStr(Banco) + Chr(13)
        SQL = SQL + " AND   Data = " + MSqlDat(DataSaldo)
        Set TblFinSaldo = AbreTabela.SqlSELECT(SQL)
        If TblFinSaldo.EOF Then
            SQL = " INSERT INTO FinSaldo (" + Chr(13)
            SQL = SQL + " Banco ," + Chr(13)
            SQL = SQL + " Data ," + Chr(13)
            SQL = SQL + " Anterior ," + Chr(13)
            SQL = SQL + " Debito ," + Chr(13)
            SQL = SQL + " Credito ," + Chr(13)
            SQL = SQL + " Atual ," + Chr(13)
            SQL = SQL + " Historico ," + Chr(13)
            SQL = SQL + " DebApres )" + Chr(13)
            SQL = SQL + " Values (" + Chr(13)
            SQL = SQL + MSqlStr(Banco) + " ," + Chr(13)
            SQL = SQL + MSqlDat(DataSaldo) + " ," + Chr(13)
            SQL = SQL + MSqlNum(Saldo) + " ," + Chr(13)
            SQL = SQL + MSqlNum(Debito) + " ," + Chr(13)
            SQL = SQL + MSqlNum(Credito) + " ," + Chr(13)
            Saldo = Saldo - Debito + Credito
            SQL = SQL + MSqlNum(Saldo) + " ," + Chr(13)
            SQL = SQL + MSqlNum(0) + " ," + Chr(13)
            SQL = SQL + MSqlNum(0) + " )"
            AbreTabela.SqlSELECT (SQL)
        Else
            SQL = " UPDATE FinSaldo SET " + Chr(13)
            SQL = SQL + " Anterior = " + MSqlNum(Saldo) + " ," + Chr(13)
            SQL = SQL + " Debito = " + MSqlNum(Debito) + " ," + Chr(13)
            SQL = SQL + " Credito = " + MSqlNum(Credito) + " ," + Chr(13)
            Saldo = Saldo - Debito + Credito
            SQL = SQL + " Atual = " + MSqlNum(Saldo) + Chr(13)
            SQL = SQL + " WHERE Banco = " + MSqlStr(Banco) + Chr(13)
            SQL = SQL + " AND   Data = " + MSqlDat(DataSaldo)
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        DataSaldo = CDate(Format(DataSaldo + 1, "DD/MM/YYYY"))
        If CDate(DataSaldo) <= CDate(DataAnaliseFinal) Then GoTo 1000
        '************************************************************************************************************************
        Me.Caption = "Efetivando"
        '************************************************************************************************************************
        SQL = " UPDATE FinMovimento SET " + Chr(13)
        SQL = SQL + " OkEfetivado  = " + MSqlStr("X") + Chr(13)
        SQL = SQL + " WHERE OkEfetivado IS NULL" + Chr(13)
        SQL = SQL + " AND   Banco = " + MSqlStr(Banco) + Chr(13)
        SQL = SQL + " AND   " + DataEfetivar + " <= " + MSqlDat(Format(TblWorkEmp("Data"), "DD/MM/YYYY"))
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Termometro.Value = Termometro.Value + 20
        '************************************************************************************************************************
        TblBanco.MoveNext
    Wend
    Set TblBanco = Nothing
    '****************************************************************************************************************************
    Me.Caption = "Zerando Saldo a Apresentar"
    '****************************************************************************************************************************
    SQL = " UPDATE FinSaldo SET " + Chr(13)
    SQL = SQL + " Historico  =  Atual , " + Chr(13)
    SQL = SQL + " DebApres  = " + AspTip + "0" + AspTip + "  " + Chr(13)
    SQL = SQL + " WHERE DebApres  <> " + AspTip + "0" + AspTip + "  " + Chr(13)
    SQL = SQL + PLstSel("A", ListaBanco, 3, "L", True, "Banco") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 5
    '****************************************************************************************************************************
    If DataEfetivar <> "Efetivar" Then
        Me.Caption = "Efetivando Saldo a Apresentar"
        '****************************************************************************************************************************
        SQL = " UPDATE FinMovimento SET " + Chr(13)
        SQL = SQL + " OkEfetivar = " + MSqlStr("X") + "  " + Chr(13)
        SQL = SQL + " WHERE Efetivar > Data "
        SQL = SQL + " AND   Efetivar <= " + MSqlDat(Format(TblWorkEmp("Data"), "DD/MM/YYYY"))
        SQL = SQL + PLstSel("A", ListaBanco, 3, "L", True, "Banco") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        Termometro.Value = Termometro.Value + 5
        '****************************************************************************************************************************
        Me.Caption = "Ajustando Saldo Histórico"
        '****************************************************************************************************************************
        SQL = " UPDATE FinSaldo SET " + Chr(13)
        SQL = SQL + " DebApres  = " + AspTip + "0" + AspTip + " , " + Chr(13)
        SQL = SQL + " Historico  = Atual " + Chr(13)
        SQL = SQL + PLstSel("W", ListaBanco, 3, "L", True, "Banco") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Termometro.Value = Termometro.Value + 5
        '************************************************************************************************************************
        Me.Caption = "Ajustando Saldo a Apresentar"
        '****************************************************************************************************************************
        SQL = " SELECT Banco, DC , Sum(Valor) AS  Valor  FROM FinMovimento " + Chr(13)
        SQL = SQL + " WHERE OkEfetivar IS NULL "
        SQL = SQL + PLstSel("A", ListaBanco, 3, "L", True, "Banco") + Chr(13)
        SQL = SQL + " AND   Efetivar > Data " + Chr(13)
        SQL = SQL + " GROUP BY Banco, DC"
        Set TblResumo = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        If Not (TblResumo.EOF) Then
            TblResumo.MoveFirst
            While Not (TblResumo.EOF)
                Banco = TblResumo("Banco")
                SQL = " SELECT DebApres FROM FinSaldo " + Chr(13)
                SQL = SQL + " WHERE Banco = " + MSqlStr(Banco)
                SQL = SQL + " AND   Data = " + MSqlDat(Format(TblWorkEmp("Data"), "DD/MM/YYYY"))
                Set TblAcumulado = AbreTabela.SqlSELECT(SQL)
                DC = TblResumo("DC")
                If DC = "D" Then
                    Valor = TblAcumulado("DebApres") - TblResumo("Valor")
                Else
                    Valor = TblAcumulado("DebApres") + TblResumo("Valor")
                End If
                Set TblAcumulado = Nothing
                '********************************************************************************************************************
                Me.Caption = "Saldo a Apresentar do Banco : " + Banco
                '********************************************************************************************************************
                SQL = " UPDATE FinSaldo SET " + Chr(13)
                MascTip = "999999999#.##": MascCpo = Valor: Mascara
                SQL = SQL + " DebApres  = " + AspTip + MascRet + AspTip + " , " + Chr(13)
                '********************************************************************************************************************
                MascTip = "999999999#.##": MascCpo = Valor: Mascara
                SQL = SQL + " Historico  = Atual - " + AspTip + MascRet + AspTip + "   " + Chr(13)
                SQL = SQL + " WHERE Banco = " + MSqlStr(Banco)
                SQL = SQL + " AND   Data = " + MSqlDat(Format(TblWorkEmp("Data"), "DD/MM/YYYY"))
                AbreTabela.SqlSELECT (SQL)
                '************************************************************************************************************************
                Termometro.Value = Termometro.Value + 1
                '************************************************************************************************************************
                TblResumo.MoveNext
            Wend
        End If
        Set TblResumo = Nothing
    End If
    '************************************************************************************************************************
    Termometro.Value = Termometro.Value + 5
    '****************************************************************************************************************************
    Me.Caption = "Marcando Saldo a Apresentar"
    '****************************************************************************************************************************
    SQL = " UPDATE FinMovimento SET " + Chr(13)
    SQL = SQL + " OkEfetivar = " + MSqlStr("X")
    SQL = SQL + " WHERE OkEfetivar IS NULL "
    SQL = SQL + " AND   Efetivar <= Data " + Chr(13)
    SQL = SQL + PLstSel("A", ListaBanco, 3, "L", True, "Banco") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    Termometro.Value = Termometro.Max
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    Unload Me
End Sub
Private Sub CmdImpOK_Click()
    FrmRelFinMovimento.Show
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

