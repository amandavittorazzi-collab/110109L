VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmFinPagarRx 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Importação do Contas a Pagar"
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
   Icon            =   "FrmFinPagarRx.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6405
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      _Version        =   65536
      _ExtentX        =   20135
      _ExtentY        =   11298
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
      Begin VB.ListBox ListaEmpresa 
         BackColor       =   &H00E3FDFB&
         Height          =   2700
         Left            =   135
         Style           =   1  'Checkbox
         TabIndex        =   16
         Top             =   1140
         Width           =   2300
      End
      Begin VB.CheckBox ChkTodos 
         Caption         =   "Check1"
         Height          =   210
         Left            =   165
         TabIndex        =   15
         ToolTipText     =   "Marcar e Desmarcar Todos"
         Top             =   900
         Width           =   160
      End
      Begin VB.CommandButton CmdVer 
         Height          =   705
         Left            =   300
         Picture         =   "FrmFinPagarRx.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Visualizar Documentos a Importar "
         Top             =   4020
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.TextBox TxtTipoPagamento 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4500
         MaxLength       =   3
         TabIndex        =   12
         Top             =   2910
         Width           =   720
      End
      Begin VB.CheckBox ChkTipoMov 
         Caption         =   "AGRUPAR POR TIPO DE MOVIMENTO PAGAMENTO"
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
         Height          =   250
         Left            =   1320
         TabIndex        =   9
         Top             =   4230
         Value           =   1  'Checked
         Width           =   4400
      End
      Begin VB.ListBox ListaData 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3660
         Left            =   6120
         TabIndex        =   6
         Top             =   1140
         Width           =   2300
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4500
         MaxLength       =   10
         TabIndex        =   8
         Top             =   2505
         Width           =   1140
      End
      Begin VB.TextBox TxtLote 
         Alignment       =   2  'Center
         ForeColor       =   &H00000080&
         Height          =   315
         Left            =   4500
         MaxLength       =   6
         TabIndex        =   4
         Top             =   2115
         Width           =   720
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   915
         Left            =   180
         Picture         =   "FrmFinPagarRx.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   5415
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Sair"
         Height          =   885
         Left            =   6140
         Picture         =   "FrmFinPagarRx.frx":149E
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   5430
         Width           =   5000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   705
         Left            =   120
         TabIndex        =   1
         Top             =   180
         Width           =   11205
         _Version        =   65536
         _ExtentX        =   19764
         _ExtentY        =   1244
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
            Alignment       =   2  'Center
            Caption         =   "Este módulo importa do Contas a Pagar os Processos Pagos"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   495
            Left            =   90
            TabIndex        =   2
            Top             =   150
            Width           =   10905
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   210
         Top             =   5070
         Visible         =   0   'False
         Width           =   10905
         _ExtentX        =   19235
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
         Picture         =   "FrmFinPagarRx.frx":17A8
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "EMPRESAS"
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
         Height          =   255
         Left            =   120
         TabIndex        =   17
         Top             =   900
         Width           =   2300
      End
      Begin VB.Image Image2 
         Height          =   720
         Left            =   10380
         Picture         =   "FrmFinPagarRx.frx":17C4
         Stretch         =   -1  'True
         Top             =   4260
         Width           =   750
      End
      Begin VB.Image Image1 
         Height          =   3975
         Left            =   8880
         Picture         =   "FrmFinPagarRx.frx":208E
         Stretch         =   -1  'True
         Top             =   990
         Width           =   2250
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Pagamento :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2775
         TabIndex        =   13
         Top             =   2910
         Width           =   1470
      End
      Begin VB.Label LblData 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "&Data Pagamento :     "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2775
         TabIndex        =   7
         Top             =   2505
         Width           =   1755
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "DATAS NÃO EFETIVADAS"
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
         Height          =   225
         Left            =   6120
         TabIndex        =   5
         Top             =   900
         Width           =   2295
      End
      Begin VB.Label LblLote 
         AutoSize        =   -1  'True
         Caption         =   "&Lote :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2775
         TabIndex        =   3
         Top             =   2115
         Width           =   465
      End
   End
End
Attribute VB_Name = "FrmFinPagarRx"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Titulo As String
Dim RegistroPrincipal As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show: DoEvents
    DoEvents
    TxtData = ""
    ChkTipoMov = 1
    If CaminhoCliente = "BALAU" Then ChkTipoMov.Value = 0
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then ChkTipoMov.Value = 0
    '****************************************************************************************************************************
    Arq = "F:\Integrado\" + CaminhoOracle + "\Financeiro\FinPagar.Txt"
    On Error Resume Next
    If ArquivExiste(Arq) Then
        Open Arq For Input As #1
        Line Input #1, WW: TxtTipoPagamento = WW
        Close #1
    End If
    '****************************************************************************************************************************
    CarregaEmpresa
    '****************************************************************************************************************************
End Sub
Private Sub CarregaEmpresa()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Empresa FROM CapProcesso "
    SQL = SQL + " WHERE PagamentoData IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   OkFinanceiro IS NULL " + Chr(13)
    SQL = SQL + " AND   PagamentoBanco  IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   PagamentoData >= " + MSqlDat(CDate(TblWorkEmp("Data")) - 30) + Chr(13)
    SQL = SQL + " AND   Cancelamento IS NULL " + Chr(13)
    SQL = SQL + Vinculo_GrupoEmpresa("AND", "Empresa", "Financeiro", TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " GROUP BY Empresa" + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT Empresa FROM CapProcesso "
    SQL = SQL + " WHERE PagamentoData IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   Cancelamento IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   OkFinanceiro IS NULL " + Chr(13)
    SQL = SQL + " AND   PagamentoBanco IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   Cancelamento >= " + MSqlDat(CDate(TblWorkEmp("Data")) - 30) + Chr(13)
    SQL = SQL + Vinculo_GrupoEmpresa("AND", "Empresa", "Financeiro", TblWorkEmp("Empresa"))
    SQL = SQL + " GROUP BY Empresa"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = " SELECT Codigo,Fantasia FROM CadEmpresa" + Chr(13)
            SQL = SQL + " WHERE Codigo = " + MSqlStr(TblCons("Empresa"))
            Set TblConsEmp = AbreTabela.SqlSELECT(SQL)
            ListaEmpresa.AddItem (TblConsEmp("Codigo") + "-" + TblConsEmp("Fantasia"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
100
    Screen.MousePointer = 0
End Sub
Private Sub ChkTodos_Click()
    If ChkTodos.Value = 0 Then
        For A = 0 To ListaEmpresa.ListCount - 1
            ListaEmpresa.Selected(A) = False
        Next A
    Else
        For A = 0 To ListaEmpresa.ListCount - 1
            ListaEmpresa.Selected(A) = True
        Next A
    End If
    ListaEmpresa.TopIndex = 0
    ListaEmpresa.ListIndex = -1
End Sub
Private Sub ListaEmpresa_Click()
    CarregaData
End Sub
Private Sub CarregaData()
    If PLstCount(ListaEmpresa) = 0 Then
        ListaData.Clear
        Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaData.Clear
    '****************************************************************************************************************************
    SQL = " SELECT PagamentoData FROM CapProcesso "
    SQL = SQL + " WHERE PagamentoData IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   OkFinanceiro IS NULL " + Chr(13)
    SQL = SQL + " AND   PagamentoBanco  IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   PagamentoData >= " + MSqlDat(CDate(TblWorkEmp("Data")) - 90) + Chr(13)
    SQL = SQL + " AND   Cancelamento IS NULL " + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + " GROUP BY PagamentoData" + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT Cancelamento FROM CapProcesso "
    SQL = SQL + " WHERE PagamentoData IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   Cancelamento IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   OkFinanceiro IS NULL " + Chr(13)
    SQL = SQL + " AND   PagamentoBanco IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   Cancelamento >= " + MSqlDat(CDate(TblWorkEmp("Data")) - 90) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + " GROUP BY Cancelamento"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaData.AddItem ("  " + Format(TblCons("PagamentoData"), "DD/MM/YYYY"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
100
    Screen.MousePointer = 0
End Sub
Private Sub ListaData_DblClick()
    DataSelecao = Trim(ListaData)
    TxtData = Trim(ListaData)
    CmdVer.Visible = True
End Sub
Private Sub CmdImpOK_Click()
    Me.Hide
    Msg = MsgBox("Já passou o verificador de Documentos Duplicados ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
    If Msg = vbNo Then
        FrmFinDocDuplo.Show
        Exit Sub
        Unload Me
    End If
    Me.Show: DoEvents
    '****************************************************************************************************************************
    If TxtLote = "" Then TxtLote.SetFocus: Exit Sub
    '****************************************************************************************************************************
    If TxtData = "" Then TxtLote.SetFocus: Exit Sub
    '****************************************************************************************************************************
    If TxtTipoPagamento = "" Then TxtTipoPagamento.SetFocus: Exit Sub
    '****************************************************************************************************************************
    Arq = "F:\Integrado\" + CaminhoOracle + "\Financeiro\FinPagar.Txt"
    Open Arq For Output As #1
    Print #1, TxtTipoPagamento
    Close #1
    '****************************************************************************************************************************
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT  Count(*) " + Chr(13)
    SQL = SQL + " FROM CapProcesso " + Chr(13)
    SQL = SQL + " WHERE OkFinanceiro IS NULL " + Chr(13)
    SQL = SQL + " AND PagamentoBanco IS NOT NULL " + Chr(13)
    SQL = SQL + " AND (PagamentoData = " + MSqlDat(TxtData) + Chr(13)
    SQL = SQL + "      OR Cancelamento = " + MSqlDat(TxtData) + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", False, "CapProcesso.Empresa") + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " (PagamentoBanco,PagamentoData,PagamentoDocumento||'-'||PagamentoEspecie) NOT IN (SELECT Banco,Data,Documento FROM  FinMovimento)" + Chr(13)
    SQL = SQL + " GROUP BY PagamentoData"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        MsgBox "Não existem registros a serem efetivados nesta data de pagamento ..." + Chr(13) + Chr(13) + "Provavelmente já existem na movimentação o mesmo número de documentos...", vbExclamation, "Atenção !!!"
        Screen.MousePointer = 0
        Unload Me
        Exit Sub
    End If
    If TblCons(0) = 0 Then
        Set TblCons = Nothing
        MsgBox "Não existem registros a serem efetivados nesta data de pagamento ..." + Chr(13) + Chr(13) + "Provavelmente já existem na movimentação o mesmo número de documentos...", vbExclamation, "Atenção !!!"
        Screen.MousePointer = 0
        Unload Me
        Exit Sub
    End If
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    SQL = " SELECT MAX(FinMovimento.Registro) AS  Registro FROM FinMovimento"
    Set TblFinMovimento = AbreTabela.SqlSELECT(SQL)
    If Not (TblFinMovimento.EOF) Then
        If IsNull(TblFinMovimento("Registro")) Then
            Registro = "0"
        Else
            Registro = CStr(Val(TblFinMovimento("Registro")))
        End If
    End If
    Set TblFinMovimento = Nothing
    '****************************************************************************************************************************
    SQL = "UPDATE CapProcesso SET " + Chr(13)
    SQL = SQL + " PagamentoEspecie = 'EP'" + Chr(13)
    SQL = SQL + " WHERE Cancelamento = " + MSqlDat(TxtData) + Chr(13)
    SQL = SQL + " AND   PagamentoEspecie <> 'EP'" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    RegImp = 0
    '****************************************************************************************************************************
    For Fase = 1 To 2
        '************************************************************************************************************************
        SQL = "DROP TABLE " + UsuarioOracle + ".ProcTmp"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "CREATE TABLE " + UsuarioOracle + ".ProcTmp"
        SQL = SQL + " ("
        SQL = SQL + " Processo VARCHAR2(9))"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT  *" + Chr(13)
        SQL = SQL + " FROM  CapProcesso " + Chr(13)
        SQL = SQL + " WHERE OkFinanceiro  IS NULL " + Chr(13)
        SQL = SQL + " AND   PagamentoBanco  IS NOT NULL " + Chr(13)
        If Fase = 1 Then
            SQL = SQL + " AND PagamentoData = " + MSqlDat(TxtData) + Chr(13)
        Else
            SQL = SQL + " AND Cancelamento = " + MSqlDat(TxtData) + Chr(13)
        End If
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", False, "Empresa") + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " (PagamentoBanco,PagamentoData,PagamentoDocumento||'-'||PagamentoEspecie) NOT IN (SELECT Banco,Data,Documento FROM  FinMovimento)" + Chr(13)
        SQL = SQL + " ORDER BY " + Chr(13)
        If ChkTipoMov.Value = 1 Then
            SQL = SQL + "CapProcesso.TipoPagamento ,"
        End If
        SQL = SQL + "PagamentoBanco ,"
        SQL = SQL + "PagamentoData ,"
        SQL = SQL + "PagamentoEspecie ,"
        SQL = SQL + "PagamentoDocumento "
        Set TblCapProcessoTmp = AbreTabela.SqlSELECT(SQL)
        If Not (TblCapProcessoTmp.EOF) Then
            Termometro.Visible = True
            Termometro.Min = 0
            Termometro.Value = 0
            Termometro.Max = PSqlCount(SQL) + 1
            '****************************************************************************************************************
            TblCapProcessoTmp.MoveFirst
            Ac = ""
            '****************************************************************************************************************
            Processos = ""
            Registro = MFormat(Registro + 1, "######")
            '****************************************************************************************************************
            While Not (TblCapProcessoTmp.EOF)
                '************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '************************************************************************************************************
                Me.Caption = "Efetivando Processo : " + TblCapProcessoTmp("Processo")
                '************************************************************************************************************
                If ChkTipoMov.Value = 1 Then
                    AcBase = TblCapProcessoTmp("TipoPagamento") + CStr(TblCapProcessoTmp("PagamentoBanco")) + CStr(TblCapProcessoTmp("PagamentoData")) + TblCapProcessoTmp("PagamentoEspecie") + TblCapProcessoTmp("PagamentoDocumento")
                Else
                    AcBase = TblCapProcessoTmp("PagamentoBanco") + CStr(TblCapProcessoTmp("PagamentoData")) + TblCapProcessoTmp("PagamentoEspecie") + TblCapProcessoTmp("PagamentoDocumento")
                End If
                If Ac = "" Then
                    Ac = AcBase
                    VrProcesso = 0
                    VrPagoJur = 0
                    VrPagoDes = 0
                    VrPago = 0
                    ProcessoBase = TblCapProcessoTmp("Processo")
                    If ChkTipoMov.Value = 1 Then
                        TipoBase = TblCapProcessoTmp("TipoPagamento")
                    Else
                        TipoBase = TxtTipoPagamento
                    End If
                End If
                If Ac <> AcBase Then
                    GoSub GeraLancamento
                    Registro = MFormat(Registro + 1, "######")
                    '********************************************************************************************************
                    Processos = ""
                    '********************************************************************************************************
                    Ac = AcBase
                    VrProcesso = 0
                    VrPagoJur = 0
                    VrPagoDes = 0
                    VrPago = 0
                    ProcessoBase = TblCapProcessoTmp("Processo")
                    If ChkTipoMov.Value = 1 Then
                        TipoBase = TblCapProcessoTmp("TipoPagamento")
                    Else
                        TipoBase = TxtTipoPagamento
                    End If
                    '********************************************************************************************************
                End If
                '************************************************************************************************************
                If Len(Processos) > 0 Then
                    Processos = Processos + ","
                End If
                Processos = Processos + MSqlStr(TblCapProcessoTmp("Processo"))
                '************************************************************************************************************
                SQL = "INSERT INTO " + UsuarioOracle + ".ProcTmp (Processo) VALUES (" + MSqlStr(TblCapProcessoTmp("Processo")) + ")"
                AbreTabela.SqlSELECT (SQL)
                '************************************************************************************************************
                VrProcesso = VrProcesso + TblCapProcessoTmp("VlrProcesso")
                If TblCapProcessoTmp("PagamentoValor") > TblCapProcessoTmp("VlrProcesso") Then
                    VrPagoJur = VrPagoJur + Abs(TblCapProcessoTmp("PagamentoValor") - TblCapProcessoTmp("VlrProcesso"))
                Else
                    VrPagoDes = VrPagoDes + Abs(TblCapProcessoTmp("PagamentoValor") - TblCapProcessoTmp("VlrProcesso"))
                End If
                '************************************************************************************************************
                If Fase = 1 Then
                    VrPago = VrPago + TblCapProcessoTmp("PagamentoValor")
                End If
                If Fase = 2 Then
                    VrPago = VrPago + TblCapProcessoTmp("VlrProcesso") - TblCapProcessoTmp("VlrDesconto") + TblCapProcessoTmp("VlrJuros")
                    VrPagoJur = 0
                    VrPagoDes = 0
                End If
                '************************************************************************************************************
                TblCapProcessoTmp.MoveNext
            Wend
            If Len(Processos) > 0 Then GoSub GeraLancamento
            Set TblCapProcessoTmp = Nothing
            '****************************************************************************************************************
            Termometro.Value = Termometro.Max
        End If
    Next Fase
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    If RegImp <> 0 Then
        MsgBox "Foram importados " + CStr(RegImp) + " Registro(s) ...", vbExclamation, "Atenção !!!"
    Else
        MsgBox "Não foi importado nenhum registro ...", vbExclamation, "Atenção !!!"
    End If
    '****************************************************************************************************************************
    Unload Me
    Exit Sub
GeraLancamento:
    '****************************************************************************************************************************
    '********************************************* PRINCIPAL ********************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT  *" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CapProcesso  " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Processo = " + AspTip + ProcessoBase + AspTip
    Set TblCapProcesso = AbreTabela.SqlSELECT(SQL)
    If Not (TblCapProcesso.EOF) Then
        If Fase = 1 Then
            '********************************************************************************************************************
            SQL = " SELECT  Registro" + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " Finmovimento " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Data = " + MSqlDat(TblCapProcesso("PagamentoData")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Tipo = " + AspTip + TipoBase + AspTip
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Banco = " + AspTip + TblCapProcesso("PagamentoBanco") + AspTip
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Documento = " + AspTip + TblCapProcesso("PagamentoDocumento") + "-" + MNull(MNull(TblCapProcesso("PagamentoEspecie"))) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                Ms = "Não Carregará o Processo : " + ProcessoBase + " Documento Duplicado ..." + Chr(13) + Chr(13)
                Ms = Ms + "Documento - Data:" + Format(TblCapProcesso("PagamentoData"), "DD/MM/YY")
                Ms = Ms + " Tipo:" + TipoBase
                Ms = Ms + " Bco :" + TblCapProcesso("PagamentoBanco")
                Ms = Ms + " Doc.:" + TblCapProcesso("PagamentoDocumento") + "-" + MNull(TblCapProcesso("PagamentoEspecie"))
                MsgBox Ms, vbExclamation, "Atenção !!!"
                Set TblCons = Nothing
                Return
            End If
            Set TblCons = Nothing
            '********************************************************************************************************************
        End If
    End If
    '****************************************************************************************************************************
    RegistroPrincipal = Registro
    '****************************************************************************************************************************
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TblWorkEmp("Empresa"): CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Lote": CpoTxt(NCpo) = TxtLote: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Banco": CpoTxt(NCpo) = TblCapProcesso("PagamentoBanco"): CpoMas(NCpo) = "###"
    If Fase = 1 Then
        NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TblCapProcesso("PagamentoData"): CpoMas(NCpo) = "##/##/####"
    Else
        NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TblCapProcesso("Cancelamento"): CpoMas(NCpo) = "##/##/####"
    End If
    NCpo = NCpo + 1: Cpo(NCpo) = "Tipo": CpoTxt(NCpo) = TipoBase: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoEntrada": CpoTxt(NCpo) = TipoBase: CpoMas(NCpo) = "###"
    '****************************************************************************************************************************
    SQL = " SELECT  Nome , Debite " + Chr(13)
    SQL = SQL + " FROM CadTipoMovimento " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo = " + AspTip + TipoBase + AspTip + " "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Debite = TblCons("Debite")
        If Fase = 1 Then
            Historico = ""
            If Not (IsNull(TblCons("Nome"))) Then
                Historico = Historico + Trim(TblCons("Nome")) + " "
            End If
        Else
            Historico = "CANCELAMENTO "
        End If
        Historico = Historico + " PROC:" + Replace(Replace(Processos, "'", ""), ",", "/")
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Historico": CpoTxt(NCpo) = Historico: CpoMas(NCpo) = "A200"
    NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = TblCapProcesso("PagamentoDocumento") + "-" + MNull(TblCapProcesso("PagamentoEspecie")): CpoMas(NCpo) = "A10"
    Liquido = Abs(VrPago)
    NCpo = NCpo + 1: Cpo(NCpo) = "Valor": CpoTxt(NCpo) = Liquido: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorFinanceiro": CpoTxt(NCpo) = Abs(VrPago): CpoMas(NCpo) = "999999999999#.##"
    If Fase = 1 Then
        If VrPago > 0 Then
            NCpo = NCpo + 1: Cpo(NCpo) = "DC": CpoTxt(NCpo) = "C": CpoMas(NCpo) = "A1"
        Else
            NCpo = NCpo + 1: Cpo(NCpo) = "DC": CpoTxt(NCpo) = "D": CpoMas(NCpo) = "A1"
        End If
    Else
        NCpo = NCpo + 1: Cpo(NCpo) = "Estorno": CpoTxt(NCpo) = "X": CpoMas(NCpo) = "A1"
        If VrPago > 0 Then
            NCpo = NCpo + 1: Cpo(NCpo) = "DC": CpoTxt(NCpo) = "D": CpoMas(NCpo) = "A1"
        Else
            NCpo = NCpo + 1: Cpo(NCpo) = "DC": CpoTxt(NCpo) = "C": CpoMas(NCpo) = "A1"
        End If
    End If
    NCpo = NCpo + 1: Cpo(NCpo) = "CCusto": CpoTxt(NCpo) = "00000": CpoMas(NCpo) = "#####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cf": CpoTxt(NCpo) = TblCapProcesso("CF"): CpoMas(NCpo) = "#######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Debite": CpoTxt(NCpo) = Debite: CpoMas(NCpo) = "###########-#"
    '****************************************************************************************************************************
    SQL = " SELECT Contabil " + Chr(13)
    SQL = SQL + " FROM  CadBanco " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + AspTip + TblCapProcesso("PagamentoBanco") + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Credite = TblCons("Contabil")
    End If
    Set TblCons = Nothing
    NCpo = NCpo + 1: Cpo(NCpo) = "Credite": CpoTxt(NCpo) = Credite: CpoMas(NCpo) = "###########-#"
    If Not (IsNull(TblCapProcesso("Predatado"))) Then
        NCpo = NCpo + 1: Cpo(NCpo) = "Efetivar": CpoTxt(NCpo) = TblCapProcesso("Predatado"): CpoMas(NCpo) = "##/##/####"
    Else
        NCpo = NCpo + 1: Cpo(NCpo) = "Efetivar": CpoTxt(NCpo) = TblCapProcesso("PagamentoData"): CpoMas(NCpo) = "##/##/####"
    End If
    NCpo = NCpo + 1: Cpo(NCpo) = "OkEfetivar": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "OkEfetivado": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Usuario": CpoTxt(NCpo) = UsuarioOracle: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "BancoTransf": CpoTxt(NCpo) = "": CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "RegistroPartida": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
    If Fase = 1 Then
        NCpo = NCpo + 1: Cpo(NCpo) = "Sistema": CpoTxt(NCpo) = "PAGAR": CpoMas(NCpo) = "A10"
    Else
        NCpo = NCpo + 1: Cpo(NCpo) = "Sistema": CpoTxt(NCpo) = "CANC.PAGAR": CpoMas(NCpo) = "A10"
    End If
    '****************************************************************************************************************************
    RegImp = RegImp + 1
    SQL = "INSERT INTO FinMovimento(" + Chr(13)
    CpoOk = False
    For A = 1 To NCpo
        If Trim(CpoTxt(A)) <> "" Then
            If CpoOk = True Then SQL = SQL + " , " + Chr(13)
            CpoOk = True
            SQL = SQL + Cpo(A)
        End If
    Next A
    SQL = SQL + " )" + Chr(13)
    SQL = SQL + "VALUES( " + Chr(13)
    CpoOk = False
    For A = 1 To NCpo
        If Trim(CpoTxt(A)) <> "" Then
            If CpoOk = True Then SQL = SQL + " , " + Chr(13)
            CpoOk = True
            If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                CpoDad = AspTip + Trim(MascRet) + AspTip
                SQL = SQL + CpoDad
            End If
            If Left(CpoMas(A), 1) = "A" Then
                CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                CpoDad = AspTip + CpoTxt(A) + AspTip
                SQL = SQL + CpoDad
            End If
            If CpoMas(A) = "##/##/####" Then
                MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                CpoDad = MascRetSql
                SQL = SQL + CpoDad
            End If
        End If
    Next A
    SQL = SQL + " )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Set TblCapProcesso = Nothing
    '****************************************************************************************************************************
    If Fase = 1 Then
        SQL = " UPDATE CapProcesso Set " + Chr(13)
        SQL = SQL + " OkFinanceiro = " + MSqlStr("X") + "," + Chr(13)
        SQL = SQL + " Financeiro = " + MSqlStr(RegistroPrincipal) + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Processo IN(SELECT Processo FROM  " + UsuarioOracle + ".ProcTmp)"
        AbreTabela.SqlSELECT (SQL)
    End If
    '************************************************************************************************************************
    If Fase = 2 Then
        SQL = " UPDATE CapProcesso Set " + Chr(13)
        SQL = SQL + " OkFinanceiro = " + MSqlStr("X") + "," + Chr(13)
        SQL = SQL + " FinanceiroCanc = " + MSqlStr(RegistroPrincipal) + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Processo IN(SELECT Processo FROM  " + UsuarioOracle + ".ProcTmp)"
        AbreTabela.SqlSELECT (SQL)
    End If
    '************************************************************************************************************************
    SQL = " DELETE " + UsuarioOracle + ".ProcTmp"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    Return
End Sub
Private Sub TxtTipopagamento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoPagamento.SelStart = 0
    TxtTipoPagamento.SelLength = Len(TxtTipoPagamento)
    TxtTipoPagamento.BackColor = &H80000016
End Sub
Private Sub TxtTipopagamento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoPagamento = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoPagamento
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipopagamento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipopagamento_LostFocus()
    TxtTipoPagamento.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoPagamento) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoPagamento: Mascara: TxtTipoPagamento = MascRet
        DescricaoTipopagamento
    End If
End Sub
Private Sub DescricaoTipopagamento()
    On Error Resume Next
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtTipoPagamento + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        MsgBox TxtTipoPagamento + "-" + TblCons("Nome"), vbExclamation, "Atenção !!!"
        If IsNull(TblCons("Financeiro")) Then
            MsgBox "TipoPagamento não definido para Financeiro", vbExclamation, "Atenção !!!"
        End If
    Else
        LblTipoPagamentoDescricao.Caption = ""
        If TxtTipoPagamento <> "" Then
            MsgBox "TipoPagamento Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtTipoPagamento.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtLote_GotFocus()
    TxtLote = "000003"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    TxtLote.SelStart = 0
    TxtLote.SelLength = Len(TxtLote)
    TxtLote.BackColor = &H80000016
End Sub
Private Sub TxtLote_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLote_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLote_LostFocus()
    TxtLote.BackColor = &H80000005
    If Len(TxtLote) <> 0 Then
        MascTip = "######": MascCpo = TxtLote: Mascara: TxtLote = MascRet
    End If
End Sub
Private Sub CmdVer_Click()
    Screen.MousePointer = vbHourglass
    Open "C:\Linner\Video" For Output As #1
    Print #1, "-------------------------------------------------------------------------------------------------------------------------------------------------------------------"
    Print #1, "PROCESSO  OR ES DOCUMENTO FORNECEDOR                             EMISSÃO   VENCTO PAGAMENTO  CANCELADO  VR.DOCUM     VR.PAGO Banco PAGAMENTO"
    Print #1, "-------------------------------------------------------------------------------------------------------------------------------------------------------------------"
    '****************************************************************************************************************************
    SQL = " SELECT * FROM (" + Chr(13)
    SQL = SQL + " SELECT * FROM CapProcesso " + Chr(13)
    SQL = SQL + " WHERE PagamentoData = " + MSqlDat(TxtData) + Chr(13)
    SQL = SQL + " AND   OkFinanceiro IS NULL " + Chr(13)
    SQL = SQL + " AND   PagamentoBanco  IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   Cancelamento IS NULL " + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT * FROM CapProcesso " + Chr(13)
    SQL = SQL + " WHERE Cancelamento = " + MSqlDat(TxtData) + Chr(13)
    SQL = SQL + " AND   OkFinanceiro IS NULL " + Chr(13)
    SQL = SQL + " AND   PagamentoBanco IS NOT NULL " + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    SQL = SQL + " ORDER BY PagamentoBanco,Processo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Total = 0
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Print #1, TblCons("Processo"); " ";
            Print #1, TblCons("Origem"); " ";
            Print #1, MLeftSt(TblCons("Especie"), 2); " ";
            Print #1, MLeftSt(TblCons("Documento"), 8); "  ";
            SQL = " SELECT Nome FROM CadFornecedor"
            SQL = SQL + " WHERE Codigo = " + MSqlStr(TblCons("Fornecedor"))
            Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
            Print #1, TblCons("Fornecedor"); "-"; MLeftSt(TblConsVinc("Nome"), 30); " ";
            Set TblConsVinc = Nothing
            Print #1, Format(TblCons("Emissao"), "DD/MM/YY"); " ";
            Print #1, Format(TblCons("Vencimento"), "DD/MM/YY"); " ";
            Print #1, Format(TblCons("PagamentoData"), "DD/MM/YY"); " ";
            If IsNull(TblCons("Cancelamento")) Then
               Print #1, "         ";
            Else
                Print #1, Format(TblCons("Cancelamento"), "DD/MM/YY"); " ";
            End If
            Print #1, MFormat(TblCons("VlrProcesso"), "9999999#,##"); " ";
            Print #1, MFormat(TblCons("PagamentoValor"), "9999999#,##"); " ";
            Total = Total + TblCons("PagamentoValor")
            SQL = " SELECT Nome FROM CadBanco"
            SQL = SQL + " WHERE Codigo = " + MSqlStr(TblCons("PagamentoBanco"))
            Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
            Print #1, TblCons("PagamentoBanco"); "-"; MLeftSt(TblConsVinc("Nome"), 30)
            Set TblConsVinc = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Print #1, "-------------------------------------------------------------------------------------------------------------------------------------------------------------------"
    Print #1, "                                                                                                           TOTAL " + MFormat(Total, "9999999#,##")
    Print #1, "-------------------------------------------------------------------------------------------------------------------------------------------------------------------"
    Close #1
    FrmReadMe.Show
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

