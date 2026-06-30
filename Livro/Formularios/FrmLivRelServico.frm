VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivRelServico 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Registro de Prestação de Serviços"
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
   Icon            =   "FrmLivRelServico.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin VB.CommandButton CmdTodosEmpresa 
      BackColor       =   &H8000000D&
      Height          =   350
      Left            =   8430
      Picture         =   "FrmLivRelServico.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   1725
      Width           =   350
   End
   Begin VB.CommandButton CmdNenhumEmpresa 
      BackColor       =   &H8000000D&
      Height          =   350
      Left            =   8430
      Picture         =   "FrmLivRelServico.frx":04D4
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   2115
      Width           =   350
   End
   Begin VB.ListBox ListaEmpresaSelecionado 
      BackColor       =   &H80000018&
      Height          =   3000
      Left            =   8790
      Sorted          =   -1  'True
      TabIndex        =   9
      Top             =   705
      Width           =   2050
   End
   Begin VB.ListBox ListaEmpresa 
      BackColor       =   &H80000018&
      Height          =   3000
      Left            =   6300
      Sorted          =   -1  'True
      TabIndex        =   8
      Top             =   705
      Width           =   2050
   End
   Begin Threed.SSFrame SSFrame1 
      Height          =   2100
      Left            =   6100
      TabIndex        =   0
      Top             =   4250
      Width           =   4965
      _Version        =   65536
      _ExtentX        =   8758
      _ExtentY        =   3704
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
      Begin VB.CommandButton CmdImprimir 
         Caption         =   "&Imprimir"
         Height          =   400
         Left            =   150
         TabIndex        =   14
         Top             =   1500
         Width           =   2250
      End
      Begin VB.TextBox TxtUltPagina 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2820
         MaxLength       =   10
         TabIndex        =   6
         Top             =   600
         Width           =   1200
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   285
         Left            =   150
         Top             =   1050
         Visible         =   0   'False
         Width           =   4650
         _ExtentX        =   8202
         _ExtentY        =   503
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   192
         Picture         =   "FrmLivRelServico.frx":069E
         FillStyle       =   1
         CaptionStyle    =   1
      End
      Begin VB.TextBox TxtDatMin 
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
         Height          =   285
         Left            =   1410
         MaxLength       =   10
         TabIndex        =   2
         Top             =   300
         Width           =   1200
      End
      Begin VB.TextBox TxtDatMax 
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
         Height          =   285
         Left            =   2820
         MaxLength       =   10
         TabIndex        =   4
         Top             =   300
         Width           =   1200
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Cancelar"
         Height          =   400
         Left            =   2520
         TabIndex        =   7
         Top             =   1500
         Width           =   2250
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   4320
         Top             =   660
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
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Próxima Pagina :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   900
         TabIndex        =   5
         Top             =   600
         Width           =   1350
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&Data :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   900
         TabIndex        =   1
         Top             =   300
         Width           =   435
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "A"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   2670
         TabIndex        =   3
         Top             =   300
         Width           =   120
      End
   End
   Begin Threed.SSFrame FraRelatorio 
      Height          =   6165
      Left            =   700
      TabIndex        =   15
      ToolTipText     =   "Duplo click para trocar nomes"
      Top             =   150
      Width           =   4305
      _Version        =   65536
      _ExtentX        =   7594
      _ExtentY        =   10874
      _StockProps     =   14
      Caption         =   "OPÇÕES DE RELATÓRIOS"
      ForeColor       =   128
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
      Font3D          =   1
      Begin VB.ListBox ListaRelatorio 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5670
         Left            =   100
         Sorted          =   -1  'True
         TabIndex        =   16
         Top             =   360
         Width           =   4035
      End
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   "SELECIONADAS"
      ForeColor       =   &H80000005&
      Height          =   225
      Left            =   8790
      TabIndex        =   13
      Top             =   465
      Width           =   2055
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   "EMPRESAS"
      ForeColor       =   &H80000005&
      Height          =   225
      Left            =   6300
      TabIndex        =   12
      Top             =   465
      Width           =   2055
   End
End
Attribute VB_Name = "FrmLivRelServico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim TabelaDestinatario As String
Dim ValorImposto As Double
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Termometro.Visible = False
    '*****************************************************************************************************************************
    Relatorios
    Me.Show
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara
    TxtDatMin = MascRet
    '****************************************************************************************************************************
    For A = 1 To 31
        If Format(CDate(MascRet) + A, "MMYY") <> Format(CDate(MascRet), "MMYY") Then Exit For
        Final = Format(CDate(MascRet) + A, "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = Final: Mascara
    TxtDatMax = MascRet
    '****************************************************************************************************************************
    If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
        TabelaDestinatario = "CadCliente"
    Else
        TabelaDestinatario = "CadDestinatario"
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa  WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        If TblCons("Codigo") <> TblWorkEmp("Empresa") Then
            ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        Else
            ListaEmpresaSelecionado.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        End If
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    TxtUltPagina = "1"
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub Relatorios()
    '*******************************************************
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Tit = Left("Titulo" + Space(40), 40) + "NomedoRpt"
    If Not (ArquivExiste(Arq)) Then
        Open Arq For Output As #1
        Print #1, Tit
        Tit = Left("Registro Fiscal Padrão" + Space(40), 40) + "LivSaida?"
        Print #1, Tit
        Close #1
    End If
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        WW = UCase(WW)
        If Len(WW) > 0 Then
            Nome = Trim(Left(WW, 40))
            Rpt = UCase(Trim(Mid(WW, 41)))
            Rpt = Replace(Rpt, UCase(".Rpt"), "")
            If InStr(Rpt, UCase("LivSaida?")) <> 0 Or (ArquivExiste(CaminhoRelatorio + Rpt + ".Rpt")) Then
                ListaRelatorio.AddItem (Left(UCase(Nome) + Space(40), 40) + UCase(Rpt))
            End If
        End If
    Wend
    Close #1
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
End Sub
Private Sub ListaEmpresa_DblClick()
    Lista = ListaEmpresa
    If Lista = "" Then Exit Sub
    ListaEmpresaSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresa.List(A)
        End If
    Next A
    ListaEmpresa.Clear
    For A = 1 To AA
        ListaEmpresa.AddItem (Cpo(A))
    Next A
    ListaEmpresa.SetFocus
End Sub
Private Sub ListaEmpresaSelecionado_DblClick()
    Lista = ListaEmpresaSelecionado
    If Lista = "" Then Exit Sub
    ListaEmpresa.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If ListaEmpresaSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresaSelecionado.List(A)
        End If
    Next A
    ListaEmpresaSelecionado.Clear
    For A = 1 To AA
        ListaEmpresaSelecionado.AddItem (Cpo(A))
    Next A
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdTodosEmpresa_Click()
    For A = 0 To ListaEmpresa.ListCount - 1
        ListaEmpresaSelecionado.AddItem (ListaEmpresa.List(A))
    Next A
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdNenhumEmpresa_Click()
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        ListaEmpresa.AddItem (ListaEmpresaSelecionado.List(A))
    Next A
    ListaEmpresaSelecionado.Clear
    ListaEmpresa.SetFocus
End Sub
Private Sub TxtUltPagina_GotFocus()
    TxtUltPagina.SelStart = 0
    TxtUltPagina.SelLength = Len(TxtUltPagina)
End Sub
Private Sub TxtUltPagina_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtUltPagina_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub ListaRelatorio_Click()
    Me.Caption = Titulo + "         " + ListaRelatorio.List(ListaRelatorio.ListIndex)
End Sub
Private Sub CmdImprimir_Click()
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção !!!"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Analisando arquivos ..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA    VARCHAR2(2),"
    SQL = SQL + " PERIODO    VARCHAR2(128),"
    SQL = SQL + " UltPagina  NUMBER(5))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        '************************************************************************************************************************
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs"
        SQL = SQL + " (EMPRESA,PERIODO,UltPagina)"
        SQL = SQL + " VALUES ("
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2)) + ","
        SQL = SQL + MSqlStr(" PERÍODO : " + TxtDatMin + " A " + TxtDatMax) + ","
        SQL = SQL + MSqlStr(Val(TxtUltPagina) - 1) + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    Next A
    '****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivServicoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivServicoRel (" + Chr(13)
    SQL = SQL + "  Empresa                    VARCHAR2(2)," + Chr(13)
    SQL = SQL + "  Registro                   VARCHAR2(8)," + Chr(13)
    SQL = SQL + "  Destinatario               VARCHAR2(7)," + Chr(13)
    SQL = SQL + "  Data                       DATE," + Chr(13)
    SQL = SQL + "  Documento                  VARCHAR2(9)," + Chr(13)
    SQL = SQL + "  CodContabil                VARCHAR2(13)," + Chr(13)
    SQL = SQL + "  Total                      NUMBER(16,4)," + Chr(13)
    SQL = SQL + "  Materiais                  NUMBER(16,4)," + Chr(13)
    SQL = SQL + "  SubEmpreiteira             NUMBER(16,4)," + Chr(13)
    SQL = SQL + "  BaseCalcServico            NUMBER(16,4)," + Chr(13)
    SQL = SQL + "  Aliquota                   NUMBER(10,3)," + Chr(13)
    SQL = SQL + "  IssDevido                  NUMBER(16,4)," + Chr(13)
    SQL = SQL + "  Irrf                       NUMBER(16,4)," + Chr(13)
    SQL = SQL + "  CSocial                    NUMBER(16,4)," + Chr(13)
    SQL = SQL + "  Pis                        NUMBER(16,4)," + Chr(13)
    SQL = SQL + "  Cofins                     NUMBER(16,4)," + Chr(13)
    SQL = SQL + "  Inss                       NUMBER(16,4)," + Chr(13)
    SQL = SQL + "  Operacoes                  NUMBER(16,4)," + Chr(13)
    SQL = SQL + "  Observacao                 VARCHAR2(255) )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Totalizando ..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivServicoRel" + Chr(13)
    SQL = SQL + " SELECT P.Empresa, " + Chr(13)
    SQL = SQL + " P.Registro, " + Chr(13)
    SQL = SQL + " P.Destinatario, " + Chr(13)
    SQL = SQL + " P.DataPedido AS Data, " + Chr(13)
    SQL = SQL + " P.Nota AS Documento, " + Chr(13)
    SQL = SQL + " P.Cfop AS CodContabil, " + Chr(13)
    SQL = SQL + " P.Valortotal AS Total, " + Chr(13)
    SQL = SQL + " P.Valortotal - P.VrServicos AS Materiais, " + Chr(13)
    SQL = SQL + " 0 AS SubEmpreiteira, " + Chr(13)
    SQL = SQL + " P.VrServicos AS BaseCalcServico, " + Chr(13)
    SQL = SQL + " S.Aliquota AS Aliquota, " + Chr(13)
    SQL = SQL + " S.Iss AS IssDevido, " + Chr(13)
    SQL = SQL + " 0 AS Irrf, " + Chr(13)
    SQL = SQL + " 0 AS CSocial, " + Chr(13)
    SQL = SQL + " S.Pis AS Pis, " + Chr(13)
    SQL = SQL + " S.Cofins AS Cofins, " + Chr(13)
    SQL = SQL + " 0 AS Inss, " + Chr(13)
    SQL = SQL + " 0 AS Operacoes, " + Chr(13)
    SQL = SQL + " NULL AS Observacao" + Chr(13)
    SQL = SQL + " FROM VendaPedido P," + Chr(13)
    SQL = SQL + "      (SELECT" + Chr(13)
    SQL = SQL + "              Registro," + Chr(13)
    SQL = SQL + "              SUM(Iss) / SUM(Total) * 100 AS Aliquota," + Chr(13)
    SQL = SQL + "              SUM(Iss) AS Iss," + Chr(13)
    SQL = SQL + "              SUM(Pis) AS Pis," + Chr(13)
    SQL = SQL + "              SUM(Cofins) AS Cofins" + Chr(13)
    SQL = SQL + "       FROM   VendaPedidoServ" + Chr(13)
    SQL = SQL + "       GROUP BY Registro" + Chr(13)
    SQL = SQL + "       ) S" + Chr(13)
    SQL = SQL + " WHERE P.Registro = S.Registro" + Chr(13)
    '**************************************************************************************************************
    SQL = SQL + " AND   P.Empresa IN ("
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2))
    Next A
    SQL = SQL + " ) " + Chr(13)
    '**************************************************************************************************************
    SQL = SQL + " AND   P.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Rpt = Replace(Replace(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), "?", TipoEmpresa), UCase(".RPT"), "") + ".RPT"
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Me.Caption = Titulo
    Screen.MousePointer = 0
    
'|----------------------------------------------------------------------------------------------------------------------------------|
'|LIVRO: 001             REGISTRO DE NOTAS FISCAIS - MODELO 53 - FATURA DE SERVICOS PRESTADOS (A TERCEIROS)             Folha: 0001 |
'|EMPRESA: GUSTAVO TESTE                                                                     MES/ANO DE INCIDENCIA:    Agosto/2012  |
'|FILIAL.: GUSTAVO TESTE                                                                                                            |
'|CNPJ...: 00.000.000/0000-00          INSCR. MUN.:                                                                                 |
'|----------------------------------------------------------------------------------------------------------------------------------|
'|  DESCRIÇÃO NF SERVIÇO  |      O P E R A C O E S   C O M   I S S   D E V I D O       |         OPERACOES SEM ISS DEVIDO           |
'|------------------------|------------------------------------------------------------|--------------------------------------------|
'|Dia|  Documento  |Op.Con|Val. Total|Materiais |Subempreit|Base Calc.|  % ISS   | ISS Dev. |                 OBSERVAÇÕES           |
'|   |             |      | I.R.R.F. | C.Social |   Pis    |  Cofins  |Valor INSS|Val. Oper.|             DESCRIÇÃO DO CLIENTE      |
'|---|-------------|------|----------|----------|----------|----------|----------|----------|---------------------------------------|

End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

