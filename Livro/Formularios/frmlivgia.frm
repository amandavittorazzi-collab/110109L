VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivGia 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Guia de Informação e Apuração de ICMS"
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
   Icon            =   "frmlivgia.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   0
      TabIndex        =   0
      Top             =   30
      Width           =   11475
      _Version        =   65536
      _ExtentX        =   20241
      _ExtentY        =   11192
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
      Begin Threed.SSCommand CmdTeste 
         Height          =   600
         Left            =   9820
         TabIndex        =   29
         ToolTipText     =   "Verificar Inconsistência nas Movimentações"
         Top             =   5655
         Width           =   645
         _Version        =   65536
         _ExtentX        =   1138
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "frmlivgia.frx":030A
      End
      Begin VB.CommandButton CmdBusCam 
         Caption         =   "..."
         Height          =   255
         Left            =   8630
         TabIndex        =   28
         Top             =   5800
         Width           =   385
      End
      Begin VB.TextBox TxtCaminho 
         Height          =   315
         Left            =   4215
         TabIndex        =   24
         Top             =   5790
         Width           =   4290
      End
      Begin VB.Frame Frame3 
         Height          =   5000
         Left            =   4080
         TabIndex        =   17
         Top             =   200
         Width           =   7035
         Begin VB.CommandButton CmdTodosEmpresa 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   3120
            Picture         =   "frmlivgia.frx":0624
            Style           =   1  'Graphical
            TabIndex        =   21
            Top             =   3075
            Width           =   350
         End
         Begin VB.CommandButton CmdNenhumEmpresa 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   3480
            Picture         =   "frmlivgia.frx":07EE
            Style           =   1  'Graphical
            TabIndex        =   20
            Top             =   3075
            Width           =   350
         End
         Begin VB.ListBox ListaEmpresaSelecionado 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   900
            Left            =   495
            Sorted          =   -1  'True
            TabIndex        =   19
            Top             =   3825
            Width           =   6000
         End
         Begin VB.ListBox ListaEmpresa 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2580
            Left            =   495
            Sorted          =   -1  'True
            TabIndex        =   18
            Top             =   465
            Width           =   6000
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   495
            TabIndex        =   23
            Top             =   3570
            Width           =   6000
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   495
            TabIndex        =   22
            Top             =   210
            Width           =   6000
         End
      End
      Begin VB.Frame Frame2 
         Height          =   5000
         Left            =   600
         TabIndex        =   1
         Top             =   210
         Width           =   3375
         Begin VB.Frame Frame5 
            Height          =   3435
            Left            =   90
            TabIndex        =   2
            Top             =   1440
            Width           =   3195
            Begin VB.CheckBox ChkSort64 
               Caption         =   "Sort 64 Bits"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Left            =   630
               TabIndex        =   27
               Top             =   1900
               Value           =   1  'Checked
               Width           =   1845
            End
            Begin VB.CheckBox ChkDipamB 
               Caption         =   "Gera Registro 30 - DIPAM-B"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   50
               TabIndex        =   26
               Top             =   1200
               Width           =   3000
            End
            Begin VB.CheckBox ChkIndustria 
               Caption         =   "Não considerar CFOP ?602 ?949 ?352"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   50
               TabIndex        =   6
               Top             =   960
               Width           =   3000
            End
            Begin VB.TextBox TxtPreEstimativa 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1300
               TabIndex        =   12
               Top             =   3060
               Width           =   1500
            End
            Begin VB.TextBox TxtSdoCredorST 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1300
               TabIndex        =   10
               Top             =   2760
               Width           =   1500
            End
            Begin VB.TextBox TxtSdoCredor 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1300
               TabIndex        =   8
               Top             =   2460
               Width           =   1500
            End
            Begin VB.CheckBox ChkGiaAnterior 
               Caption         =   "GIA Mês Anterior foi entregue em Disquete"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   50
               TabIndex        =   5
               Top             =   720
               Width           =   3000
            End
            Begin VB.CheckBox ChkCigarro 
               Caption         =   "Estonará Cigarro e Gás do Faturamento"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   50
               TabIndex        =   4
               Top             =   450
               Width           =   3000
            End
            Begin VB.CheckBox ChkEstorno 
               Caption         =   "Estorno de Débito"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   50
               TabIndex        =   3
               Top             =   180
               Width           =   3000
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               Caption         =   "Pré Estimativa :"
               Height          =   210
               Left            =   75
               TabIndex        =   11
               Top             =   3120
               Width           =   1095
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               Caption         =   "Saldo Credor ST:"
               Height          =   210
               Left            =   75
               TabIndex        =   9
               Top             =   2820
               Width           =   1230
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "Saldo Credor :"
               Height          =   210
               Left            =   75
               TabIndex        =   7
               Top             =   2520
               Width           =   1035
            End
         End
         Begin VB.Image Image1 
            Height          =   1215
            Left            =   200
            Picture         =   "frmlivgia.frx":09B8
            Top             =   180
            Width           =   2910
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   11010
         Top             =   330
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
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   600
         Left            =   10440
         TabIndex        =   16
         ToolTipText     =   "Sair"
         Top             =   5655
         Width           =   705
         _Version        =   65536
         _ExtentX        =   1244
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "frmlivgia.frx":C2C2
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   600
         Left            =   840
         TabIndex        =   14
         ToolTipText     =   "Gerar Arquivo "
         Top             =   5655
         Width           =   495
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "frmlivgia.frx":C5DC
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   285
         Left            =   390
         Top             =   5250
         Visible         =   0   'False
         Width           =   10740
         _ExtentX        =   18944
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
         Picture         =   "frmlivgia.frx":C8F6
         FillStyle       =   1
         CaptionStyle    =   1
      End
      Begin Threed.SSCommand CmdFiltrar 
         Height          =   600
         Left            =   420
         TabIndex        =   13
         ToolTipText     =   "Filtrar Dados"
         Top             =   5655
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "frmlivgia.frx":C912
      End
      Begin Threed.SSCommand CmdValidar 
         Height          =   600
         Left            =   1350
         TabIndex        =   15
         ToolTipText     =   "Validar"
         Top             =   5640
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "frmlivgia.frx":CEAC
      End
      Begin Threed.SSCommand CmdRel 
         Height          =   600
         Left            =   9175
         TabIndex        =   30
         ToolTipText     =   "Relatório demostração dos valores referente a Dipam-B"
         Top             =   5655
         Width           =   645
         _Version        =   65536
         _ExtentX        =   1138
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "frmlivgia.frx":D786
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Caminho do Arquivo :"
         Height          =   210
         Left            =   2655
         TabIndex        =   25
         Top             =   5820
         Width           =   1545
      End
   End
End
Attribute VB_Name = "FrmLivGia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DatMinSql As String
Dim DatMaxSql As String
Dim DatProxSql As String
Dim TabelaDestinatario As String
Private Reg30%
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Termometro.Visible = False
    Me.Show
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara
    DatMinSql = MascRetSql
    '****************************************************************************************************************************
    For A = 1 To 31
        If Format(CDate(MascRet) + A, "MMYY") <> Format(CDate(MascRet), "MMYY") Then Exit For
        Final = Format(CDate(MascRet) + A, "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = Final: Mascara
    DatMaxSql = MascRetSql
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = CDate(Final) + 1: Mascara
    DatProxSql = MascRetSql
    '****************************************************************************************************************************
    If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
        TabelaDestinatario = "CadCliente"
    Else
        TabelaDestinatario = "CadDestinatario"
    End If
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa"
    SQL = SQL + " WHERE  Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
'    SQL = SQL + " WHERE  Codigo IN (SELECT Associacao FROM CadEmpresaGrupo WHERE Sistema = " + MSqlStr(UCase("Livros")) + " AND (Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " OR Associacao = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
'    SQL = SQL + " ORDER BY Codigo"
    If Not (ArquivExiste("F:\Util\Sort64.exe")) Then
        MsgBox "Geração não autorizada. " + Chr(13) + "No caminho F:\Util, não foi encontrado o arquivo Sort64.exe." + Chr(13) + "Revise a instalação e tente novamente.", vbExclamation, "Atenção !!!"
        CmdFiltrar.Enabled = False
    Else
        CmdFiltrar.Enabled = True
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        'ListaEmpresa.AddItem (TblCons("Codigo") + "-" + Left(TblCons("Fantasia") + Space(20), 20) + TblCons("Nome"))
        ListaEmpresaSelecionado.AddItem (TblCons("Codigo") + "-" + Left(TblCons("Fantasia") + Space(20), 20) + TblCons("Nome"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CmdFiltrar.Width = 2000
    CmdFiltrar.Left = 400
    CmdFiltrar.Top = 5650
    CmdImpOk.Width = 2000
    CmdImpOk.Left = 400
    CmdImpOk.Top = 5650
    CmdValidar.Width = 2000
    CmdValidar.Left = 400
    CmdValidar.Top = 5650
    '****************************************************************************************************************************
    CmdFiltrar.Visible = True
    CmdImpOk.Visible = False
    CmdValidar.Visible = False
    '****************************************************************************************************************************
    If Dir("F:\GIA", vbDirectory) = "" Then
        MkDir "F:\GIA"
    End If
    TxtCaminho = "F:\GIA\"
    CaminhoGeraTxt = ""
'    Arq = CaminhoRelatorio + "GIACAM.TXT"
'    If ArquivExiste(Arq) Then
'        Open Arq For Input As #1
'        Line Input #1, WW
'        TxtCaminho = WW
'    Else
'        TxtCaminho = TxtCaminho + "F:\"
'    End If
'    Close #1
    '****************************************************************************************************************************
    TxtCaminho = UCase(TxtCaminho)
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
Private Sub CmdImpOK_Click()
    Dim Cnpj As String
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    CmdImpOk.Enabled = False
    '****************************************************************************************************************************
    Dim ValorIcms_St As Double
    '****************************************************************************************************************************
    Dim UF(29) As String
    UF(0) = "XX"
    UF(1) = "AC"
    UF(2) = "AL"
    UF(3) = "AP"
    UF(4) = "AM"
    UF(5) = "BA"
    UF(6) = "CE"
    UF(7) = "DF"
    UF(8) = "ES"
    UF(10) = "GO"
    UF(12) = "MA"
    UF(13) = "MT"
    UF(28) = "MS"
    UF(14) = "MG"
    UF(15) = "PA"
    UF(16) = "PB"
    UF(17) = "PR"
    UF(18) = "PE"
    UF(19) = "PI"
    UF(22) = "RJ"
    UF(20) = "RN"
    UF(21) = "RS"
    UF(23) = "RO"
    UF(24) = "RR"
    UF(25) = "SC"
    UF(26) = "SP"
    UF(27) = "SE"
    UF(29) = "TO"
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    For Axa = 1 To Len(TblConsEmpresa("Ie"))
        If Mid$(TblConsEmpresa("Ie"), Axa, 1) >= "0" And Mid$(TblConsEmpresa("Ie"), Axa, 1) <= "9" Then
            Cpo = Cpo + Mid$(TblConsEmpresa("Ie"), Axa, 1)
        End If
    Next Axa
    InscEstadual = Right$("000000000000" + Cpo, 12)
    '****************************************************************************************************************************
    For Axa = 1 To Len(TblConsEmpresa("Cnpj"))
        If Mid$(TblConsEmpresa("Cnpj"), Axa, 1) >= "0" And Mid$(TblConsEmpresa("Cnpj"), Axa, 1) <= "9" Then
            Cpo = Cpo + Mid$(TblConsEmpresa("Cnpj"), Axa, 1)
        End If
    Next Axa
    Cnpj = Right$("00000000000000" + Cpo, 14)
    '****************************************************************************************************************************
    Empresa = TblWorkEmp("Empresa")
    '****************************************************************************************************************************
    Arq = PastaLinner + "GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".TXT"
    Open Arq For Output As #1
    '****************************************************************************************************************************
    '********************************************* REGISTRO HEADER **************************************************************
    '****************************************************************************************************************************
    Print #1, "            ";                                           'Inscricao
    Print #1, "00";                                                     'Empresa
    Print #1, "00";                                                     'Tipo de Registro
    Print #1, "00000";                                                  'Identificador Sequencia
    Print #1, "01";                                                     '001/002-Identificador de Registro
    Print #1, "01";                                                     '003/004-Tipo de Documento
    Print #1, Format(Date, "YYYYMMDD");                                 '005/012-Data Geracao
    Print #1, Left(Time, 2); Mid(Time, 4, 2); Mid(Time, 7, 2);          '013/018-Hora
    Print #1, "0000";                                                   '019/022-Versao Nova Gia (Zeros)
    Print #1, "0210";                                                   '023/026-Versao Pre
    Print #1, "????"                                                    '027/030-Total de Registro CR
    '****************************************************************************************************************************
    '********************************************* REGISTRO CR05 ****************************************************************
    '****************************************************************************************************************************
    Print #1, InscEstadual;                                             'Inscricao
    Print #1, Empresa;                                                  'Empresa
    Print #1, "05";                                                     'Tipo de Registro
    Print #1, "000"; Empresa;                                           'Identificador Sequencia
    Print #1, "05";                                                     '001/002-Identificador de Registro
    Print #1, InscEstadual;                                             '003/014-Inscricao
    Print #1, Cnpj;                                                     '015/028-Cnpj
    Print #1, "0000000";                                                '029/035-Cnae
    Print #1, TblConsLivEmpresa("RegTrib");                             '036/037-Regime Tributario
    Print #1, Format(TblWorkEmp("Data"), "YYYYMM");                     '038/043-Referencia AAAAMM
    If TblConsLivEmpresa("RegTrib") = "02" Then
        Print #1, Format(TblWorkEmp("Data"), "YYYYMM");                 '044/049-Referencia Inicial AAAAMM
    Else
        Print #1, "000000";                                             '044/049-Referencia Inicial AAAAMM
    End If
    Print #1, TblConsLivEmpresa("GiaTipo");                             '050/051-GiaTipo
    Print #1, "1";                                                      '052/052-C/Movimento
    If TblConsLivEmpresa("GiaTipo") = "02" Then
        Print #1, "1";                                                  '053/053-Não Transmitida
    Else
        Print #1, "0";                                                  '053/053-Transmitida
    End If
    MascTip = "###############": MascCpo = Int(MVal(TxtSdoCredor) * 100 + 0.5): Mascara
    Print #1, MascRet;                                                  '054/068-Saldo Credor
    MascTip = "###############": MascCpo = Int(MVal(TxtSdoCredorST) * 100 + 0.5): Mascara
    Print #1, MascRet;                                                  '069/085-Saldo Credor ST
    Print #1, "61616918000154";                                         '084/094-Cnpj Linner
    Print #1, "0";                                                      '098/098-Origem do Arquivo
    MascTip = "###############": MascCpo = Int(MVal(TxtPreEstimativa) * 100 + 0.5): Mascara
    Print #1, MascRet;                                                  '099/113-Icms Pre Estimativa
    Print #1, String$(32, "0");                                         '114/145-Chave Interna
    Print #1, "0000";                                                   '146/149-Qtd.Reg CR07
    Print #1, "????";                                                   '150/153-Qtd.Reg CR10
    Print #1, "!!!!";                                                   '154/157-Qtd.Reg CR20
    Print #1, "@@@@";                                                   '158/161-Qtd.Reg CR30
    Print #1, "^^^^"                                                    '162/165-Qtd.Reg CR31
    '****************************************************************************************************************************
    '********************************************* REGISTRO CR10 - SAIDAS *******************************************************
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivSaidaGiaCfop "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivSaidaGiaCfop AS" + Chr(13)
    SQL = SQL + " SELECT Cfop,ROUND(SUM(NVL(ValorIcms_St,0)),2) AS ValorIcms_St" + Chr(13)
    SQL = SQL + " FROM VendaPedidoItem" + Chr(13)
    SQL = SQL + " WHERE Registro IN (SELECT Registro FROM " + "T" + UsuarioCodigo + "_LivSaidaGia)" + Chr(13)
    SQL = SQL + " GROUP BY Cfop" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " Sum(ValorContabil) AS ValorContabil," + Chr(13)
    SQL = SQL + " Sum(BaseCalculoIcms) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " Sum(ImpostoIcms) AS ImpostoIcms," + Chr(13)
    SQL = SQL + " Sum(IsentasIcms) AS IsentasIcms, " + Chr(13)
    SQL = SQL + " Sum(OutrasIcms) AS OutrasIcms," + Chr(13)
    SQL = SQL + " Sum(IcmsSt) AS IcmsSt, " + Chr(13)
    SQL = SQL + " Sum(ImpostoIpi) AS ImpostoIpi" + Chr(13)
    SQL = SQL + " FROM ( " + Chr(13)
    SQL = SQL + " SELECT Cfop, UF," + Chr(13)
    SQL = SQL + " ROUND(Sum(ValorContabil),2) AS ValorContabil," + Chr(13)
    SQL = SQL + " ROUND(Sum(BaseCalculoIcms),2) AS BaseCalculoIcms, " + Chr(13)
    SQL = SQL + " ROUND(Sum(ImpostoIcms),2) AS ImpostoIcms, " + Chr(13)
    SQL = SQL + " ROUND(Sum(IsentasIcms),2) AS IsentasIcms, " + Chr(13)
    SQL = SQL + " ROUND(Sum(OutrasIcms),2) AS OutrasIcms, " + Chr(13)
    SQL = SQL + " CASE WHEN SUBSTR(Cfop,1,1)='2' OR SUBSTR(Cfop,1,1)='6' THEN" + Chr(13)
    SQL = SQL + "                 0" + Chr(13)
    SQL = SQL + "            ELSE " + Chr(13)
    SQL = SQL + "                 ROUND(Sum(IcmsSt),2)" + Chr(13)
    SQL = SQL + "            END" + Chr(13)
    SQL = SQL + "           AS  IcmsSt," + Chr(13)
    SQL = SQL + " ROUND(Sum(ImpostoIpi),2) AS ImpostoIpi " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "T" + UsuarioCodigo + "_LivSaidaGia " + Chr(13)
    SQL = SQL + " WHERE Cfop Not IN ('5605') " + Chr(13)
    SQL = SQL + " GROUP BY Cfop,UF) A" + Chr(13)
    SQL = SQL + " GROUP BY Cfop" + Chr(13)
    SQL = SQL + " ORDER BY Cfop" + Chr(13)
'
'    SQL = " SELECT" + Chr(13)
'    SQL = SQL + "  Cfop," + Chr(13)
'    SQL = SQL + "  SUM (ValorContabil) AS ValorContabil," + Chr(13)
'    SQL = SQL + "  SUM (BaseCalculoIcms) AS BaseCalculoIcms," + Chr(13)
'    SQL = SQL + "  SUM (ImpostoIcms) AS ImpostoIcms," + Chr(13)
'    SQL = SQL + "  SUM (IsentASIcms) AS IsentASIcms," + Chr(13)
'    SQL = SQL + "  SUM (OutrasIcms) AS OutrasIcms," + Chr(13)
'    SQL = SQL + "  SUM (IcmsSt) AS IcmsSt," + Chr(13)
'    SQL = SQL + "  SUM (ValorIcms_St) AS ValorIcms_St," + Chr(13)
'    SQL = SQL + "  SUM (ImpostoIpi) AS ImpostoIpi" + Chr(13)
'    SQL = SQL + "  FROM   (" + Chr(13)
'    SQL = SQL + "  SELECT" + Chr(13)
'    SQL = SQL + "  T.Registro," + Chr(13)
'    SQL = SQL + "  T.Cfop," + Chr(13)
'    SQL = SQL + "  ROUND (SUM (T.ValorContabil) ,2) AS ValorContabil," + Chr(13)
'    SQL = SQL + "  ROUND (SUM (T.BaseCalculoIcms) ,2) AS BaseCalculoIcms," + Chr(13)
'    SQL = SQL + "  ROUND (SUM (T.ImpostoIcms) ,2) AS ImpostoIcms," + Chr(13)
'    SQL = SQL + "  ROUND (SUM (T.IsentASIcms) ,2) AS IsentASIcms," + Chr(13)
'    SQL = SQL + "  ROUND (SUM (T.OutrasIcms) ,2) AS OutrasIcms," + Chr(13)
'    SQL = SQL + "  ROUND (SUM (I.ValorIcms_St) ,2) AS ValorIcms_St," + Chr(13)
'    SQL = SQL + "  CASE WHEN SUBSTR (T.Cfop,1,1) = '2' OR SUBSTR (T.Cfop,1,1) = '6' THEN" + Chr(13)
'    SQL = SQL + "                  0" + Chr(13)
'    SQL = SQL + "             ELSE" + Chr(13)
'    SQL = SQL + "                  ROUND (SUM (T.IcmsSt) ,2)" + Chr(13)
'    SQL = SQL + "             END" + Chr(13)
'    SQL = SQL + "            AS  IcmsSt," + Chr(13)
'    SQL = SQL + "  ROUND (SUM (T.ImpostoIpi) ,2) AS ImpostoIpi" + Chr(13)
'    SQL = SQL + "  FROM" + Chr(13)
'    SQL = SQL + "  T" + UsuarioCodigo + "_LivSaidaGia T," + Chr(13)
'    SQL = SQL + "  VendaPedidoItem I" + Chr(13)
'    SQL = SQL + "  WHERE T.Registro = I.Registro" + Chr(13)
'    SQL = SQL + "  AND   T.Cfop = I.Cfop" + Chr(13)
'    SQL = SQL + "  AND   T.Cfop NOT IN ('5605')" + Chr(13)
'    SQL = SQL + "  GROUP BY" + Chr(13)
'    SQL = SQL + "  T.Registro," + Chr(13)
'    SQL = SQL + "  T.Cfop) A" + Chr(13)
'    SQL = SQL + "  GROUP BY Cfop" + Chr(13)
'    SQL = SQL + "  ORDER BY Cfop" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
           'SQL = " SELECT SUM(I.ValorIcms_St) AS SubstitituidoSaida" + Chr(13)
           'SQL = SQL + " FROM VendaPedido V, " + Chr(13)
           'SQL = SQL + "      VendaPedidoItem I" + Chr(13)
           'SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
           'SQL = SQL + " AND   V.Empresa = " + MSqlStr(Empresa) + Chr(13)
           'SQL = SQL + " AND   V.DataPedido BETWEEN " + DatMinSql + " AND " + DatMaxSql
           'SQL = SQL + " AND   V.Nota IS NOT NULL" + Chr(13)
           'SQL = SQL + " AND   V.CanceladoOk IS NULL" + Chr(13)
           'SQL = SQL + " AND   (V.ValorContabil >0  OR (V.ValorContabil = 0 OR V.Icms <> 0))" + Chr(13)
           'SQL = SQL + " AND   I.Cfop = " + MSqlStr(TblCons("Cfop"))
           'Set TblConsSubSaida = AbreTabela.SqlSELECT(SQL)
           'SubstitituidoSaida = MVal(TblConsSubSaida("SubstitituidoSaida"))
           'Set TblConsSubSaida = Nothing
        
            SQL = " SELECT * FROM " + "T" + UsuarioCodigo + "_LivSaidaGiaCfop WHERE Cfop = " + MSqlStr(TblCons("Cfop"))
            Set TblConsIcms_St = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsIcms_St.EOF) Then
                ValorIcms_St = TblConsIcms_St("ValorIcms_St")
            Else
                ValorIcms_St = 0
            End If
            Set TblConsIcms_St = Nothing
            
            Print #1, InscEstadual;                                         'Inscricao
            Print #1, Empresa;                                              'Empresa
            Print #1, "10";                                                 'Tipo de Registro
            Print #1, "0"; TblCons("Cfop");                                 'Identificador Sequencia
            Print #1, "10";                                                 '001/002-Identificador de Registro
            Print #1, TblCons("Cfop");                                      '003/006-Cfop
            Print #1, "00";                                                 '007/008-Compl.Cfop
            MascTip = "###############": MascCpo = Int(TblCons("ValorContabil") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '009/023-ValorContabil
            MascTip = "###############": MascCpo = Int(TblCons("BaseCalculoIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '024/038-BaseCalculoIcms
            MascTip = "###############": MascCpo = Int(TblCons("ImpostoIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '039/053-ImpostoIcms
            MascTip = "###############": MascCpo = Int(TblCons("IsentasIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '054/068-IsentasIcms
            MascTip = "###############": MascCpo = Int(TblCons("OutrasIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '069/083-OutrasIcms
            
            
            
            
            MascTip = "###############": MascCpo = Int(ValorIcms_St * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '084/098-ValorSTributaria
            
            
            If Mid(TblCons("Cfop"), 2, 3) <> "405" Then
               MascTip = "###############": MascCpo = Int(TblCons("IcmsSt") * 100 + 0.5): Mascara
            Else
               MascTip = "###############": MascCpo = "0": Mascara
            End If
            Print #1, MascRet;                                              '099/113-IcmsSt
            
            
            MascTip = "###############": MascCpo = "0": Mascara
            Print #1, MascRet;                                              '114/128-ValorImpostoRetido
            MascTip = "###############": MascCpo = Int(TblCons("ImpostoIpi") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '129/143-OutrosImpostos
            
           'MascTip = "###############": MascCpo = "0": Mascara
           'Print #1, MascRet;                                              '114/128-ValorImpostoRetido
           'MascTip = "###############": MascCpo = Int(TblCons("ImpostoIpi") * 100 + 0.5): Mascara
           'Print #1, MascRet;                                              '129/143-OutrosImpostos
            
            
            
            
            Print #1, "????"                                                '144/147-Qtd.Reg CR10
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '************************************************************************************************************************
    '***************************************** REGISTRO CR10 - ENTRADAS *****************************************************
    '************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " Sum(ValorContabil) AS ValorContabil," + Chr(13)
    SQL = SQL + " Sum(BaseCalculoIcms) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " Sum(ImpostoIcms) AS ImpostoIcms," + Chr(13)
    SQL = SQL + " Sum(ImpostoIpi) AS ImpostoIpi," + Chr(13)
    SQL = SQL + " Sum(OutrasIpi) AS OutrasIpi," + Chr(13)
    SQL = SQL + " Sum(IsentasIcms) AS IsentasIcms, " + Chr(13)
    SQL = SQL + " Sum(OutrasIcms) AS OutrasIcms," + Chr(13)
    SQL = SQL + " Sum(IcmsSt) AS IcmsSt" + Chr(13)
    SQL = SQL + " FROM ( " + Chr(13)
    SQL = SQL + " SELECT Cfop, UF," + Chr(13)
    SQL = SQL + " ROUND(Sum(ValorContabil),2) AS ValorContabil," + Chr(13)
    SQL = SQL + " ROUND(Sum(BaseCalculoIcms),2) AS BaseCalculoIcms, " + Chr(13)
    SQL = SQL + " ROUND(Sum(ImpostoIcms),2) AS ImpostoIcms, " + Chr(13)
    SQL = SQL + " ROUND(Sum(ImpostoIpi),2) AS ImpostoIpi, " + Chr(13)
    SQL = SQL + " ROUND(Sum(OutrasIpi),2) AS OutrasIpi, " + Chr(13)
    SQL = SQL + " ROUND(Sum(IsentasIcms),2) AS IsentasIcms, " + Chr(13)
    SQL = SQL + " ROUND(Sum(OutrasIcms),2) AS OutrasIcms, " + Chr(13)
    SQL = SQL + " ROUND(Sum(IcmsSt),2) AS IcmsST" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "T" + UsuarioCodigo + "_LivEntradaGia " + Chr(13)
    SQL = SQL + " GROUP BY Cfop,UF) A" + Chr(13)
    SQL = SQL + " GROUP BY Cfop" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        While Not (TblCons.EOF)
            Print #1, InscEstadual;                                         'Inscricao
            Print #1, Empresa;                                              'Empresa
            Print #1, "10";                                                 'Tipo de Registro
            Print #1, "0"; TblCons("Cfop");                                 'Identificador Sequencia
            Print #1, "10";                                                 '001/002-Identificador de Registro
            Print #1, TblCons("Cfop");                                      '003/006-Cfop
            Print #1, "00";                                                 '007/008-Compl.Cfop
            MascTip = "###############": MascCpo = Int(TblCons("ValorContabil") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '009/023-ValorContabil
            MascTip = "###############": MascCpo = Int(TblCons("BaseCalculoIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '024/038-BaseCalculoIcms
            MascTip = "###############": MascCpo = Int(TblCons("ImpostoIcms") * 100): Mascara
            Print #1, MascRet;                                              '039/053-ImpostoIcms
            MascTip = "###############": MascCpo = Int(TblCons("IsentasIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '054/068-IsentasIcms
            MascTip = "###############": MascCpo = Int(TblCons("OutrasIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '069/083-OutrasIcms
            MascTip = "###############": MascCpo = "0": Mascara
            Print #1, MascRet;                                              '084/098-ValorSTributaria
            Print #1, MascRet;                                              '099/113-IcmsSt
            If Left(TblCons("Cfop"), 1) > "4" Then
                MascTip = "###############": MascCpo = "0": Mascara
            Else
                MascTip = "###############": MascCpo = Int(TblCons("IcmsSt") * 100 + 0.5): Mascara
            End If
            Print #1, MascRet;                                              '114/128-ValorImpostoRetido
            OutrosImpostos = Int((TblCons("ValorContabil") - TblCons("BaseCalculoIcms") - TblCons("IsentasIcms") - TblCons("OutrasIcms") - TblCons("IcmsSt") - TblCons("ImpostoIpi")) * 100 + 0.5)
           'MascTip = "###############": MascCpo = Int(TblCons("ImpostoIpi") * 100 + 0.5): Mascara
            MascTip = "###############": MascCpo = Int(TblCons("OutrasIpi") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '129/143-OutrosImpostos
            Print #1, "????"                                                '144/147-Qtd.Reg CR10
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO CR14 - SAIDAS *******************************************************
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " Cfop ,UF," + Chr(13)
    SQL = SQL + " ROUND(Sum(ValorContabilNc),2) AS ValorContabilNc," + Chr(13)
    SQL = SQL + " ROUND(Sum(BaseCalculoIcmsNc),2) AS BaseCalculoIcmsNc," + Chr(13)
    SQL = SQL + " ROUND(Sum(ValorContabil),2) AS ValorContabil," + Chr(13)
    SQL = SQL + " ROUND(Sum(BaseCalculoIcms),2) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " ROUND(Sum(ImpostoIcms),2) AS ImpostoIcms," + Chr(13)
    SQL = SQL + " ROUND(Sum(IsentasIcms),2) AS IsentasIcms," + Chr(13)
    SQL = SQL + " ROUND(Sum(OutrasIcms),2) AS OutrasIcms," + Chr(13)
    SQL = SQL + " CASE WHEN SUBSTR(Cfop,1,1)='2' OR SUBSTR(Cfop,1,1)='6' THEN" + Chr(13)
    SQL = SQL + "                 0" + Chr(13)
    SQL = SQL + "            ELSE " + Chr(13)
    SQL = SQL + "                 ROUND(Sum(IcmsSt),2)" + Chr(13)
    SQL = SQL + "            END" + Chr(13)
    SQL = SQL + "           AS  IcmsSt" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "T" + UsuarioCodigo + "_LivSaidaGia " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " LPAD(Cfop,1) IN (" + MSqlStr("2") + "," + MSqlStr("6") + ")"
    SQL = SQL + " GROUP BY Cfop,UF "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        While Not (TblCons.EOF)
            Print #1, InscEstadual;                                         'Inscricao
            Print #1, Empresa;                                              'Empresa
            Print #1, "10";                                                 'Tipo de Registro
            Print #1, "0"; TblCons("Cfop");                                 'Identificador Sequencia
            Print #1, "14";                                                 '001/002-Identificador de Registro
            For A = 0 To 29
                If UF(A) = TblCons("Uf") Then
                    MascTip = "##": MascCpo = A: Mascara
                    Print #1, MascRet;                                      '003/004-UF
                    Exit For
                End If
            Next A
            If TblCons("ValorContabilNc") = 0 Then
                MascTip = "###############": MascCpo = Int(TblCons("ValorContabil") * 100 + 0.5): Mascara
            Else
                MascTip = "###############": MascCpo = "0": Mascara
            End If
            Print #1, MascRet;                                              '005/019-ValorContabil
            If TblCons("ValorContabilNc") = 0 Then
                MascTip = "###############": MascCpo = Int(TblCons("BaseCalculoIcms") * 100 + 0.5): Mascara
            Else
                MascTip = "###############": MascCpo = "0": Mascara
            End If
            Print #1, MascRet;                                              '020/034-BaseCalculoIcms
            MascTip = "###############": MascCpo = Int(TblCons("ValorContabilNc") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '035/049-ValorContabilNc
            MascTip = "###############": MascCpo = Int(TblCons("BaseCalculoIcmsNc") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '050/064-BaseCalculoIcmsNc
            MascTip = "###############": MascCpo = Int(TblCons("ImpostoIcms") * 100): Mascara
            Print #1, MascRet;                                              '065/079-ImpostoIcms
            MascTip = "###############": MascCpo = Int(TblCons("OutrasIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '080/094-OutrasIcms
            MascTip = "###############": MascCpo = Int(TblCons("IcmsSt") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '095/109-ValorSTributaria
            MascTip = "###############": MascCpo = "0": Mascara
            Print #1, MascRet;                                              '110/124-Petroleo/Energia
            MascTip = "###############": MascCpo = "0": Mascara
            Print #1, MascRet;                                              '125/139-Valor Outros Impostos
            Print #1, "@";                                                  '140/140-Valor Beneficiario
            Print #1, "????"                                                '141/144-TOTAL REG
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO CR14 - ENTRADAS *****************************************************
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " Cfop,UF," + Chr(13)
    SQL = SQL + " ROUND(Sum(ValorContabilNc),2) AS ValorContabilNc," + Chr(13)
    SQL = SQL + " ROUND(Sum(BaseCalculoIcmsNc),2) AS BaseCalculoIcmsNc," + Chr(13)
    SQL = SQL + " ROUND(Sum(ValorContabil),2) AS ValorContabil," + Chr(13)
    SQL = SQL + " ROUND(Sum(BaseCalculoIcms),2) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " ROUND(Sum(ImpostoIcms),2) AS ImpostoIcms," + Chr(13)
    SQL = SQL + " ROUND(Sum(ImpostoIpi),2) AS ImpostoIpi," + Chr(13)
    SQL = SQL + " ROUND(Sum(IsentasIcms),2) AS IsentasIcms," + Chr(13)
    SQL = SQL + " ROUND(Sum(OutrasIcms),2) AS OutrasIcms," + Chr(13)
    SQL = SQL + " ROUND(Sum(IcmsSt),2) AS IcmsSt " + Chr(13)
    SQL = SQL + " FROM "
    SQL = SQL + "T" + UsuarioCodigo + "_LivEntradaGia "
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " LPAD(Cfop,1) IN (" + MSqlStr("2") + "," + MSqlStr("6") + ")"
    SQL = SQL + " GROUP BY Cfop,UF "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        While Not (TblCons.EOF)
            Print #1, InscEstadual;                                         'Inscricao
            Print #1, Empresa;                                              'Empresa
            Print #1, "10";                                                 'Tipo de Registro
            Print #1, "0"; TblCons("Cfop");                                 'Identificador Sequencia
            Print #1, "14";                                                 '001/002-Identificador de Registro
            For A = 0 To 29
                If UF(A) = TblCons("Uf") Then
                    MascTip = "##": MascCpo = A: Mascara
                    Print #1, MascRet;                                      '003/004-UF
                    Exit For
                End If
            Next A
            MascTip = "###############": MascCpo = Int(TblCons("ValorContabil") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '005/019-ValorContabil
            MascTip = "###############": MascCpo = Int(TblCons("BaseCalculoIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '020/034-BaseCalculoIcms
            MascTip = "###############": MascCpo = Int(TblCons("ValorContabilNc") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '035/049-ValorContabilNc
            MascTip = "###############": MascCpo = Int(TblCons("BaseCalculoIcmsNc") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '050/064-BaseCalculoIcmsNc
            MascTip = "###############": MascCpo = Int(TblCons("ImpostoIcms") * 100): Mascara
            Print #1, MascRet;                                              '065/079-ImpostoIcms
            MascTip = "###############": MascCpo = Int(TblCons("OutrasIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '080/094-OutrasIcms
            If Mid(TblCons("Cfop"), 1, 1) = "1" Or Mid(TblCons("Cfop"), 1, 1) = "5" Then
                MascTip = "###############": MascCpo = Int(TblCons("IcmsSt") * 100 + 0.5): Mascara
                Print #1, MascRet;                                          '095/109-ValorSTributaria
            Else
                MascTip = "###############": MascCpo = "0": Mascara
                Print #1, MascRet;                                          '095/109-ValorSTributaria
            End If
            MascTip = "###############": MascCpo = "0": Mascara
            Print #1, MascRet;                                              '110/124-Petroleo/Energia
            If Mid(TblCons("Cfop"), 1, 1) = "2" Or Mid(TblCons("Cfop"), 1, 1) = "6" Then
                MascTip = "###############": MascCpo = Int(TblCons("IcmsSt") * 100 + 0.5): Mascara
                Print #1, MascRet;                                          '125/139-Valor Outros Impostos
            Else
                MascTip = "###############": MascCpo = "0": Mascara
                Print #1, MascRet;                                          '125/139-Valor Outros Impostos
            End If
            Print #1, "@";                                                  '140/140-Valor Beneficiario
            Print #1, "????"                                                '141/144-TOTAL REG
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO CR30 ****************************************************************
    '****************************************************************************************************************************
    If ChkDipamB.Value = 1 Then
    
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " ROUND(Sum(E.ValorContabil),2) AS ValorContabil," + Chr(13)
        SQL = SQL + " ROUND(Sum(E.BaseCalculoIcms),2) AS BaseCalculoIcms," + Chr(13)
        SQL = SQL + " ROUND(Sum(E.ImpostoIcms),2) AS  ImpostoIcms," + Chr(13)
        SQL = SQL + " ROUND(Sum(E.IsentasIcms),2) AS IsentasIcms," + Chr(13)
        SQL = SQL + " ROUND(Sum(E.OutrasIcms),2) AS OutrasIcms," + Chr(13)
        SQL = SQL + "           P.NOME," + Chr(13)
        SQL = SQL + "           M.CODIGO," + Chr(13)
        SQL = SQL + "           G.PROPRIOTERCEIROS" + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + "T" + UsuarioCodigo + "_LivEntradaGia E, " + Chr(13)
        SQL = SQL + "CadFornecedor F, " + Chr(13)
        SQL = SQL + "CadMunicipio P, " + Chr(13)
        SQL = SQL + "CadMunicipioPaulista M, " + Chr(13)
        SQL = SQL + "Estgems G " + Chr(13)
        SQL = SQL + " WHERE SUBSTR(E.Cfop,1,1)='1'" + Chr(13)
        SQL = SQL + " And F.Codigo = E.Fornecedor" + Chr(13)
        SQL = SQL + " And F.Codmunicipio = SUBSTR(P.Codigo,1,2)||SUBSTR(P.Codigo,4)" + Chr(13)
        SQL = SQL + " And P.Nome = M.Nome" + Chr(13)
        SQL = SQL + " And E.Registro = G.Registro" + Chr(13)
        SQL = SQL + " And G.ProprioTerceiros = 'P'" + Chr(13)
        'SQL = SQL + " AND SUBSTR(G.RegFiscal,2,1) = 'U'" + Chr(13)
        SQL = SQL + " And F.Tipo = '11'" + Chr(13)
        SQL = SQL + " Group By P.Nome, M.Codigo,G.Proprioterceiros " + Chr(13)
        SQL = SQL + " Order By M.Codigo " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            Reg30% = 0
            While Not (TblCons.EOF)
                N1 = 0: N2 = 0: N3 = 0
                If Not IsNull(TblCons("BaseCalculoIcms")) Then N1 = TblCons("BaseCalculoIcms")
                If Not IsNull(TblCons("IsentasIcms")) Then N2 = TblCons("IsentasIcms")
                If Not IsNull(TblCons("OutrasIcms")) Then N3 = TblCons("OutrasIcms")
                NT = N1 + N2 + N3
                CodDIP = "00000": If Not IsNull(TblCons("Codigo")) Then CodDIP = Format(TblCons("Codigo"), "00000")
                '*****************************************************************************************************************
                Reg30% = Reg30% + 1
                Print #1, InscEstadual;                                         'Inscricao
                Print #1, Empresa;                                              'Empresa
                Print #1, "30";                                                 '001/002-Tipo de Registro
                Print #1, CodDIP;                                               '003/007-Código de um Município Paulista
                Print #1, "00000";                                              '008/012-Identificador Sequencia
                Print #1, "30";                                                 '013/014-Tipo de Registro
                Print #1, "11";                                                 '015/016-Codigo da DIPAM-B
                Print #1, CodDIP;                                               '017/021-Código de um Município Paulista
                MascTip = "###############": MascCpo = Int(NT * 100 + 0.5): Mascara
                Print #1, MascRet                                               '022/037-Valor associado ao CódDIP
                TblCons.MoveNext
            Wend
        Else
            MsgBox UCase("Não Existem Movimento para o Registro 30"), vbCritical, "Atenção   !!!"
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '********************************************* REGISTRO CR18 ****************************************************************
    '****************************************************************************************************************************
'    SQL = " SELECT LivEntradaGia.UF||LivEntradaGia.Cfop AS UFC," + Chr(13)
'    SQL = SQL + " LivEntradaGia.NumeracaoInicial AS NF," + Chr(13)
'    SQL = SQL + " LivEntradaGia.DataEmissao AS Data," + Chr(13)
'    SQL = SQL + " ROUND(LivEntradaGia.ValorContabil,2) AS Valor," + Chr(13)
'    SQL = SQL + " Destinatario.CnpjCpf AS Cnpj," + Chr(13)
'    SQL = SQL + " Cep.Codigo AS CodMun" + Chr(13)
'    SQL = SQL + " FROM "
'    SQL = SQL + "T" + UsuarioCodigo + "_LivSaidaGia LivSaidaGia, "
'    SQL = SQL + " " + TabelaDestinatario + " Destinatario ,Cep  " + Chr(13)
'    SQL = SQL + " WHERE " + Chr(13)
'    SQL = SQL + " Destinatario.Cep = Cep.Codigo " + Chr(13)
'    SQL = SQL + " AND " + Chr(13)
'    SQL = SQL + " Destinatario.Codigo = LivSaidaGia.Destinatario"
'    SQL = SQL + " AND " + Chr(13)
'    SQL = SQL + " LivSaidaGia.UF IN ("
'    SQL = SQL + MSqlStr("AC") + ","
'    SQL = SQL + MSqlStr("AP") + ","
'    SQL = SQL + MSqlStr("AM") + ","
'    SQL = SQL + MSqlStr("RO") + ","
'    SQL = SQL + MSqlStr("RR") + ")"
'    SQL = SQL + " AND "
'    SQL = SQL + " LPAD(LivSaidaGia.CFOP,1)= " + MSqlStr("6")
'    Set TblCons = AbreTabela.SqlSELECT(SQL)
'    If Not (TblCons.EOF) Then
'        While Not (TblCons.EOF)
'            Print #1, InscEstadual;                                       'Inscricao
'            Print #1, Empresa;                                            'Empresa
'            Print #1, "18";                                               'Tipo de Registro
'            Print #1, "00000";                                            'Identificador Sequencia
'            Print #1, "18";                                               '001/002-Identificador de Registro
'            Print #1, PFORMAT(TblCons("NF"),"#########");                 '003/011-NF
'            Print #1, Format(TblCons("Data"), "YYYYMMDD");                '012/019-Data
'            MascTip = "###############": MascCpo = Int(TblCons("Valor") * 100 + 0.5): Mascara
'            Print #1, MascRet;                                            '020/036-Valor
'            MascTip = "##############": MascCpo = TblCons("Cnpj"): Mascara
'            Print #1, MascRet;                                            '037/050-Cnpj
'            Print #1, Left(TblCons("CodMun"), 5)                          '051/055-Cod.Municipio
'            TblCons.MoveNext
'        Wend
'    End If
'    Set TblCons = Nothing
'    '****************************************************************************************************************************
'    '********************************************* REGISTRO CR18 ****************************************************************
'    '****************************************************************************************************************************
'    SQL = " SELECT LivEntradaGia.UF||LivEntradaGia.Cfop AS UFC," + Chr(13)
'    SQL = SQL + " LivEntradaGia.NumeracaoInicial AS NF," + Chr(13)
'    SQL = SQL + " LivEntradaGia.DataEmissao AS Data," + Chr(13)
'    SQL = SQL + " ROUND(LivEntradaGia.ValorContabil,2) AS Valor," + Chr(13)
'    SQL = SQL + " Destinatario.CnpjCpf AS Cnpj," + Chr(13)
'    SQL = SQL + " Cep.Codigo AS CodMun" + Chr(13)
'    SQL = SQL + " FROM "
'    SQL = SQL + "T" + UsuarioCodigo + "_LivEntradaGia LivEntradaGia, "
'    SQL = SQL + " " + TabelaDestinatario + " Destinatario ,Cep  " + Chr(13)
'    SQL = SQL + " WHERE " + Chr(13)
'    SQL = SQL + " Destinatario.Cep = Cep.Codigo " + Chr(13)
'    SQL = SQL + " AND " + Chr(13)
'    SQL = SQL + " Destinatario.Codigo = LivEntradaGia.Destinatario"
'    SQL = SQL + " AND " + Chr(13)
'    SQL = SQL + " LivEntradaGia.UF IN ("
'    SQL = SQL + MSqlStr("AC") + ","
'    SQL = SQL + MSqlStr("AP") + ","
'    SQL = SQL + MSqlStr("AM") + ","
'    SQL = SQL + MSqlStr("RO") + ","
'    SQL = SQL + MSqlStr("RR") + ")"
'    SQL = SQL + " AND "
'    SQL = SQL + " LPAD(LivEntradaGia.CFOP,1)= " + MSqlStr("6")
'    Set TblCons = AbreTabela.SqlSELECT(SQL)
'    If Not (TblCons.EOF) Then
'        While Not (TblCons.EOF)
'            Print #1, InscEstadual;                                       'Inscricao
'            Print #1, Empresa;                                            'Empresa
'            Print #1, "18";                                               'Tipo de Registro
'            Print #1, "00000";                                            'Identificador Sequencia
'            Print #1, "18";                                               '001/002-Identificador de Registro
'            PFORMAT(TblCons("NF"),"#########");                           '003/011-NF
'            Print #1, Format(TblCons("Data"), "YYYYMMDD");                '012/019-Data
'            MascTip = "###############": MascCpo = Int(TblCons("Valor") * 100 + 0.5): Mascara
'            Print #1, MascRet;                                            '020/036-Valor
'            MascTip = "##############": MascCpo = TblCons("Cnpj"): Mascara
'            Print #1, MascRet;                                            '037/050-Cnpj
'            Print #1, Left(TblCons("CodMun"), 5)                          '051/055-Cod.Municipio
'            TblCons.MoveNext
'        Wend
'    End If
'    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO CR20 ****************************************************************
    '****************************************************************************************************************************
    'SQL = " SELECT A.GiaSubItem, SUM(V.Valor) AS Valor, MAX(A.GiaFormaLegal) AS GiaFormaLegal, MAX(A.GiaOcorrencia) AS GiaOcorrencia " + Chr(13)
    'SQL = SQL + " FROM LivCodApuracao A, LivCodApuracaoVr V " + Chr(13)
    'SQL = SQL + " WHERE A.Codigo = V.Codigo" + Chr(13)
    'SQL = SQL + " AND A.GiaSubItem IS NOT NULL" + Chr(13)
    'SQL = SQL + " AND V.MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    'SQL = SQL + " AND V.EMPRESA = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    'SQL = SQL + " GROUP BY A.GiaSubItem"
    'SQL = SQL + " ORDER BY A.GiaSubItem"
    SQL = " SELECT GiaSubItem," + Chr(13)
    SQL = SQL + "  SUM(Valor) AS Valor," + Chr(13)
    SQL = SQL + "  GiaFormaLegal," + Chr(13)
    SQL = SQL + "  GiaOcorrencia" + Chr(13)
    SQL = SQL + " FROM (SELECT A.GiaSubItem," + Chr(13)
    SQL = SQL + "              SUM(V.Valor) AS Valor," + Chr(13)
    SQL = SQL + "              MAX(A.GiaFormaLegal) AS GiaFormaLegal," + Chr(13)
    SQL = SQL + "              MAX(A.GiaOcorrencia) As GiaOcorrencia" + Chr(13)
    SQL = SQL + "         FROM LivCodApuracao   A," + Chr(13)
    SQL = SQL + "              LivCodApuracaoVr V" + Chr(13)
    SQL = SQL + "        WHERE A.Codigo = V.Codigo" + Chr(13)
    SQL = SQL + "          AND A.GiaSubItem IS NOT NULL" + Chr(13)
    SQL = SQL + "          AND V.MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + "          AND V.EMPRESA = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "          AND V.Transferencia IS NULL " + Chr(13)
    SQL = SQL + "          AND A.GiaSubItem NOT IN ('002.18', '002.19', '007.29', '007.30')" + Chr(13)
    SQL = SQL + "     GROUP BY A.GiaSubItem" + Chr(13)
    SQL = SQL + "     UNION ALL" + Chr(13)
    SQL = SQL + "       SELECT CodSubItem AS GiaSubItem," + Chr(13)
    SQL = SQL + "              SUM(ValTrans) AS Valor," + Chr(13)
    SQL = SQL + "              '' AS GiaFormaLegal," + Chr(13)
    SQL = SQL + "              '' AS GiaOcorrencia" + Chr(13)
    SQL = SQL + "          From LivCodApuracaoTransGia" + Chr(13)
    SQL = SQL + "         WHERE MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + "           AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "      GROUP BY CodSubItem" + Chr(13)
    SQL = SQL + "      UNION ALL" + Chr(13)
    SQL = SQL + "         SELECT '007.99' AS GiaSubItem," + Chr(13)
    SQL = SQL + "                SUM(EI.ValorIcms_Simples) AS Valor," + Chr(13)
    SQL = SQL + "                'Artigo 63 do XI do RICMS/00' AS GiaFormaLegal," + Chr(13)
    SQL = SQL + "                'Crédito de ICMS de empresa do simples nacional' AS GiaOcorrencia" + Chr(13)
    SQL = SQL + "           FROM EstgemsItem EI" + Chr(13)
    SQL = SQL + "          INNER JOIN Estgems E ON EI.Registro = E.Registro" + Chr(13)
    SQL = SQL + "          INNER JOIN CadFornecedor F ON E.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + "          WHERE E.Data BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + "            AND E.Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + "            AND E.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + "            AND F.Simples = 'S'" + Chr(13)
    SQL = SQL + "      ) A" + Chr(13)
    SQL = SQL + "    WHERE Valor > 0" + Chr(13)
    SQL = SQL + " GROUP BY GiaSubItem," + Chr(13)
    SQL = SQL + "          GiaFormaLegal," + Chr(13)
    SQL = SQL + "          GiaOcorrencia" + Chr(13)
    SQL = SQL + " ORDER BY GiaSubItem" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        While Not (TblCons.EOF)
            Print #1, InscEstadual;                                       'Inscricao
            Print #1, Empresa;                                            'Empresa
            Print #1, "20";                                               'Tipo de Registro
            Print #1, MFormat(TblCons("GiaSubItem"), "{#####}");          'Identificador Sequencia
            Print #1, "20";                                               '001/002-Identificador de Registro
            Print #1, MFormat(TblCons("GiaSubItem"), "{#####}");          '003/007-SubItem
            MascTip = "###############": MascCpo = Int(TblCons("Valor") * 100 + 0.5): Mascara
            Print #1, MascRet;                                            '008/022-Valor
            Print #1, "0";                                                '022/022-OutST
            If Right(TblCons("GiaSubItem"), 2) = "99" Then
                Print #1, MLeftSt(TblCons("GiaFormaLegal"), 100);
            Else
                Print #1, Space(100);                                     '023/122-FLegal
            End If
            If Right(TblCons("GiaSubItem"), 2) = "99" Then
                Print #1, MLeftSt(TblCons("GiaOcorrencia"), 300);
            Else
                Print #1, Space(300);                                     '123/422-Ocorrência
            End If
            Print #1, "????";                                             '423/426-Total CR=25
            Print #1, "0000";                                             '427/430-Total CR=26
            Print #1, "0000";                                             '431/434-Total CR=27
            Print #1, "0000"                                              '435/438-Total CR=28

            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO CR25 ****************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT SUM(ValTrans) AS Valor," + Chr(13)
    SQL = SQL + "  IE AS Inscricao," + Chr(13)
    SQL = SQL + "  CodSubItem" + Chr(13)
    SQL = SQL + " FROM LivCodApuracaoTransGia" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "   AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " GROUP BY CodSubItem, IE" + Chr(13)
    SQL = SQL + " ORDER BY CodSubItem, IE" + Chr(13)
    Set TblCons1 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons1.EOF) Then
        While Not (TblCons1.EOF)
            Print #1, InscEstadual;                                       'Inscricao
            Print #1, Empresa;                                            'Empresa
            Print #1, "20";                                               'Tipo de Registro
            Print #1, MFormat(TblCons1("CodSubItem"), "{#####}");         'Identificador Sequencia
            Print #1, "25";                                               '001/002-Identificador de Registro
            Print #1, MFormat(TblCons1("Inscricao"), "{############}");    '003/0014-SubItem
            MascTip = "###############": MascCpo = Int(TblCons1("Valor") * 100 + 0.5): Mascara
            Print #1, MascRet                                             '015/029-Valor
            TblCons1.MoveNext
        Wend
    End If
    Set TblCons1 = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO CR31 ****************************************************************
    '****************************************************************************************************************************
    Close
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CmdFiltrar.Visible = False
    CmdImpOk.Visible = False
    CmdValidar.Visible = True
    '****************************************************************************************************************************
    CmdImpOk.Enabled = True
    '****************************************************************************************************************************
    CmdValidar_Click
    '****************************************************************************************************************************
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub CmdFiltrar_Click()
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox UCase("Selecione pelo menos uma Empresa"), vbCritical, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    CmdFiltrar.Enabled = False
    '****************************************************************************************************************************
    SQL = "SELECT Cep FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    SQL = "SELECT Uf FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
    Set TblConsCep = AbreTabela.SqlSELECT(SQL)
    EmpresaUF = TblConsCep("UF")
    Set TblConsCep = Nothing
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Count(*)  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaPedido," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais," + Chr(13)
    SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
    SQL = SQL + " Cep," + Chr(13)
    SQL = SQL + " CadTipoMovimento " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " VendaPedido.Registro = VendaPedidoFiscais.Registro " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Destinatario.Cep = Cep.Codigo " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedido.Empresa IN ("
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2))
    Next A
    SQL = SQL + " ) " + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedido.DataPedido BETWEEN " + DatMinSql + " AND " + DatMaxSql
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedido.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedido.CanceladoOk IS NULL" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " (VendaPedido.ValorContabil >0  OR (VendaPedido.ValorContabil = 0 OR VendaPedido.Icms <> 0))" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.Cfop >= " + MSqlStr("5000") + Chr(13)
    If ChkIndustria.Value = 1 Then
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SUBSTR(VendaPedidoFiscais.Cfop,2,3) NOT IN (" + MSqlStr("602") + "," + MSqlStr("949") + "," + MSqlStr("352") + ")"
    End If
    SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
    SQL = SQL + " AND CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND SUBSTR(VendaPedidoFiscais.CFOP,2,3) NOT IN ('929') " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = TblCons(0) + 1
    '****************************************************************************************************************************
    'TEMPORARIOS
    '****************************************************************************************************************************
    SQL = "DELETE LivSaidaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivSaidaGia"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_LivSaidaGia  AS SELECT * FROM LivSaidaTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = "DELETE LivEntradaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivEntradaGia"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_LivEntradaGia  AS SELECT * FROM LivEntradaTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    Titulo = Me.Caption
    '****************************************************************************************************************************
    'PEDIDOS
    '****************************************************************************************************************************
    Me.Caption = Titulo + "   FATURAMENTO ..."
    Dim TblConsVendaPedido As Recordset
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " VendaPedido.Registro," + Chr(13)
    SQL = SQL + " VendaPedido.UsuarioCadastro," + Chr(13)
    SQL = SQL + " VendaPedido.RegFiscal," + Chr(13)
    SQL = SQL + " VendaPedido.DataPedido," + Chr(13)
    SQL = SQL + " VendaPedido.Nota," + Chr(13)
    SQL = SQL + " VendaPedido.Serie," + Chr(13)
    SQL = SQL + " VendaPedido.Destinatario," + Chr(13)
    SQL = SQL + " VendaPedido.Icms AS IcmsBaseTotal," + Chr(13)
    SQL = SQL + " VendaPedido.ValorContabil," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.Cfop," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.TipoMovimento," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.Decreto," + Chr(13)
    '------------------------------------------------------
    '          DECODE PARA COMPLEMENTO DE ICMS
    '------------------------------------------------------
    SQL = SQL + " DECODE(VendaPedido.SituacaoDocFiscal,'06', 0, VendaPedidoFiscais.IcmsBase + VendaPedidoFiscais.IcmsIsento + VendaPedidoFiscais.IcmsOutras  + VendaPedidoFiscais.IpiCredito + VendaPedidoFiscais.IcmsSt) As Contabil," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IcmsBase," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.Aliquota," + Chr(13)
    '------------------------------------------------------
    '          DECODE PARA COMPLEMENTO DE ICMS
    '------------------------------------------------------
    SQL = SQL + " DECODE(VendaPedido.SituacaoDocFiscal,'06', VendaPedido.Icms, VendaPedidoFiscais.IcmsImposto) As IcmsImposto," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IcmsIsento," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IcmsOutras AS IcmsOutras," + Chr(13)
    'SQL = SQL + " VendaPedidoFiscais.IcmsOutras," + Chr(13)
    SQL = SQL + " NVL(VendaPedidoFiscais.IcmsSt,0)  AS IcmsSt," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IpiBase," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IpiCredito AS IpiCredito," + Chr(13)
    'SQL = SQL + " VendaPedidoFiscais.IpiCredito," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IpiIsento, " + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IpiOutras, " + Chr(13)
    SQL = SQL + " Cep.UF AS UF, " + Chr(13)
    SQL = SQL + " Destinatario.IeRg AS IeRg  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaPedido," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais," + Chr(13)
    SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
    SQL = SQL + " Cep," + Chr(13)
    SQL = SQL + " CadTipoMovimento " + Chr(13)
    SQL = SQL + " WHERE VendaPedido.Registro = VendaPedidoFiscais.Registro " + Chr(13)
    SQL = SQL + " AND   Destinatario.Cep = Cep.Codigo " + Chr(13)
    SQL = SQL + " AND   Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
    SQL = SQL + " AND   VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
    SQL = SQL + " AND   SUBSTR(VendaPedido.Cfop,2,3) NOT IN ('605', '602')" + Chr(13)
    SQL = SQL + " AND   SUBSTR(VendaPedidoFiscais.CFOP,2,3) NOT IN ('929') " + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedido.Empresa IN ("
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2))
    Next A
    SQL = SQL + " ) " + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedido.DataPedido BETWEEN " + DatMinSql + " AND " + DatMaxSql
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedido.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedido.CanceladoOk IS NULL" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " (VendaPedido.ValorContabil >0  OR (VendaPedido.ValorContabil = 0 OR VendaPedido.Icms <> 0))" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.Cfop >= " + MSqlStr("5000") + Chr(13)
    If ChkIndustria.Value = 1 Then
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SUBSTR(VendaPedidoFiscais.Cfop,2,3) NOT IN (" + MSqlStr("602") + "," + MSqlStr("949") + "," + MSqlStr("352") + ")"
    End If
    SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
    SQL = SQL + " AND CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
    'SQL = SQL + " AND VendaPedido.Registro = '01005973'" + Chr(13)                      ' DESMARQUE PARA TESTE"
    SQL = SQL + " ORDER BY VendaPedido.DataPedido, VendaPedido.Registro " + Chr(13)
    Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsVendaPedido.EOF) Then
        TblConsVendaPedido.MoveFirst
        '************************************************************************************************************************
        While Not (TblConsVendaPedido.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            If Mid(TblConsVendaPedido("Cfop"), 2, 3) <> "929" Then
                SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivSaidaGia (" + Chr(13)
                SQL = SQL + " Registro, " + Chr(13)
                SQL = SQL + " Empresa, " + Chr(13)
                SQL = SQL + " Usuario, " + Chr(13)
                SQL = SQL + " RegFiscal, " + Chr(13)
                SQL = SQL + " DataEmissao, " + Chr(13)
                SQL = SQL + " Especie, " + Chr(13)
                SQL = SQL + " NumeracaoInicial, " + Chr(13)
                SQL = SQL + " NumeracaoFinal, " + Chr(13)
                SQL = SQL + " Serie, " + Chr(13)
                SQL = SQL + " SubSerie, " + Chr(13)
                SQL = SQL + " Destinatario, " + Chr(13)
                SQL = SQL + " TipoMovimento, " + Chr(13)
                SQL = SQL + " Decreto, " + Chr(13)
                SQL = SQL + " NaturezaDip, " + Chr(13)
                SQL = SQL + " Cfop, " + Chr(13)
                SQL = SQL + " Ciopi, " + Chr(13)
                SQL = SQL + " Referencia, " + Chr(13)
                SQL = SQL + " UF, " + Chr(13)
                SQL = SQL + " ValorContabil, " + Chr(13)
                SQL = SQL + " BaseCalculoIcms, " + Chr(13)
                SQL = SQL + " ValorContabilNC, " + Chr(13)
                SQL = SQL + " BaseCalculoIcmsNC, " + Chr(13)
                SQL = SQL + " AliquotaIcms, " + Chr(13)
                SQL = SQL + " ImpostoIcms, " + Chr(13)
                SQL = SQL + " IsentasIcms, " + Chr(13)
                SQL = SQL + " OutrasIcms, " + Chr(13)
                SQL = SQL + " IcmsST, " + Chr(13)
                SQL = SQL + " Complemento, " + Chr(13)
                SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                SQL = SQL + " AliquotaIpi, " + Chr(13)
                SQL = SQL + " ImpostoIpi, " + Chr(13)
                SQL = SQL + " IsentasIpi, " + Chr(13)
                SQL = SQL + " OutrasIpi, " + Chr(13)
                SQL = SQL + " Observacao) " + Chr(13)
                SQL = SQL + " VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblConsVendaPedido("Registro")) + ", " + Chr(13)                   'Registro
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                            'Empresa
                SQL = SQL + MSqlStr(TblConsVendaPedido("UsuarioCadastro")) + ", " + Chr(13)            'Usuario
                SQL = SQL + MSqlStr(TblConsVendaPedido("RegFiscal")) + ", " + Chr(13)                  'RegFiscal
                MascTip = "##/##/####": MascCpo = TblConsVendaPedido("DataPedido"): Mascara
                SQL = SQL + MascRetSql + ", " + Chr(13)                                                'DataEmissao
                If TblConsVendaPedido("Serie") <> "CT" Then
                    SQL = SQL + MSqlStr("NF") + ", " + Chr(13)                                         'Especie
                Else
                    SQL = SQL + MSqlStr("CT") + ", " + Chr(13)                                         'Especie
                End If
                SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoInicial
                SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoFinal
                If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                    If TblConsVendaPedido("Serie") <> "CT" Then
                        SQL = SQL + MSqlStr(TblConsVendaPedido("Serie")) + ", " + Chr(13)              'Serie
                    Else
                        SQL = SQL + MSqlStr("UN") + ", " + Chr(13)                                     'Serie
                    End If
                Else
                    SQL = SQL + MSqlStr("1") + ", " + Chr(13)                                          'Serie
                End If
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'SubSerie
                SQL = SQL + MSqlStr(TblConsVendaPedido("Destinatario")) + ", " + Chr(13)               'Destinatario
                SQL = SQL + MSqlStr(TblConsVendaPedido("TipoMovimento")) + ", " + Chr(13)              'TipoMovimento
                SQL = SQL + MSqlStr(TblConsVendaPedido("Decreto")) + ", " + Chr(13)                    'Decreto
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'NaturezaDip
                SQL = SQL + MSqlStr(TblConsVendaPedido("Cfop")) + ", " + Chr(13)                       'Cfop
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Ciopi
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Referencia
                SQL = SQL + MSqlStr(TblConsVendaPedido("UF")) + ", " + Chr(13)                         'UF
                SQL = SQL + MSqlNum(TblConsVendaPedido("Contabil")) + ", " + Chr(13)                   'ValorContabil
                SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsBase")) + ", " + Chr(13)                   'BaseCalculoIcms
                If TblConsVendaPedido("IeRg") = "ISENTO" Then
                    SQL = SQL + MSqlNum(TblConsVendaPedido("Contabil")) + ", " + Chr(13)               'ValorContabilNC
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsBase")) + ", " + Chr(13)               'BaseCalculoIcmsNC
                Else
                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                          'ValorContabilNC
                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                          'BaseCalculoIcmsNC
                End If
                SQL = SQL + MSqlNum(TblConsVendaPedido("Aliquota")) + ", " + Chr(13)                   'AliquotaIcms
                If TblConsVendaPedido("IcmsBaseTotal") <> 0 And TblConsVendaPedido("ValorContabil") = 0 Then
                    Imposto = MVal(TblConsVendaPedido("IcmsBaseTotal"))
                Else
                    'Imposto = MVal(TblConsVendaPedido("IcmsBase")) * MVal(TblConsVendaPedido("Aliquota")) / 100
                    Imposto = MVal(TblConsVendaPedido("IcmsImposto"))
                End If
                'Imposto = Int(Imposto * 100 + 0.5) / 100
                SQL = SQL + MSqlNum(Imposto) + ", " + Chr(13)                                          'ImpostoIcms
                SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsIsento")) + ", " + Chr(13)                 'IsentasIcms
                SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsOutras")) + ", " + Chr(13)                 'OutrasIcms
                SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsSt")) + ", " + Chr(13)                     'IcmsST
                COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaPedido("IpiCredito"))
                SQL = SQL + MSqlNum(COMPLEMENTO) + ", " + Chr(13)                                      'Complemento
                SQL = SQL + MSqlNum(TblConsVendaPedido("IpiBase")) + ", " + Chr(13)                    'BaseCalculoIpi
                If TblConsVendaPedido("IpiBase") <> 0 Then
                    AliquotaIpi = TblConsVendaPedido("IpiCredito") / TblConsVendaPedido("IpiBase") * 100
                Else
                    AliquotaIpi = 0
                End If
                SQL = SQL + MSqlNum(AliquotaIpi) + ", " + Chr(13)                                      'AliquotaIpi
                SQL = SQL + MSqlNum(TblConsVendaPedido("IpiCredito")) + ", " + Chr(13)                 'ImpostoIpi
                SQL = SQL + MSqlNum(TblConsVendaPedido("IpiIsento")) + ", " + Chr(13)                  'IsentasIpi
                SQL = SQL + MSqlNum(TblConsVendaPedido("IpiOutras")) + ", " + Chr(13)                  'OutrasIpi
                SQL = SQL + MSqlStr(" ") + ") "                                                        'Observacao
                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivSaidaGia (" + Chr(13)
                SQL = SQL + " Registro, " + Chr(13)
                SQL = SQL + " Empresa, " + Chr(13)
                SQL = SQL + " Usuario, " + Chr(13)
                SQL = SQL + " RegFiscal, " + Chr(13)
                SQL = SQL + " DataEmissao, " + Chr(13)
                SQL = SQL + " Especie, " + Chr(13)
                SQL = SQL + " NumeracaoInicial, " + Chr(13)
                SQL = SQL + " NumeracaoFinal, " + Chr(13)
                SQL = SQL + " Serie, " + Chr(13)
                SQL = SQL + " SubSerie, " + Chr(13)
                SQL = SQL + " Destinatario, " + Chr(13)
                SQL = SQL + " TipoMovimento, " + Chr(13)
                SQL = SQL + " Decreto, " + Chr(13)
                SQL = SQL + " NaturezaDip, " + Chr(13)
                SQL = SQL + " Cfop, " + Chr(13)
                SQL = SQL + " Ciopi, " + Chr(13)
                SQL = SQL + " Referencia, " + Chr(13)
                SQL = SQL + " UF, " + Chr(13)
                SQL = SQL + " ValorContabil, " + Chr(13)
                SQL = SQL + " BaseCalculoIcms, " + Chr(13)
                SQL = SQL + " ValorContabilNc, " + Chr(13)
                SQL = SQL + " BaseCalculoIcmsNc, " + Chr(13)
                SQL = SQL + " AliquotaIcms, " + Chr(13)
                SQL = SQL + " ImpostoIcms, " + Chr(13)
                SQL = SQL + " IsentasIcms, " + Chr(13)
                SQL = SQL + " OutrasIcms, " + Chr(13)
                SQL = SQL + " IcmsST, " + Chr(13)
                SQL = SQL + " Complemento, " + Chr(13)
                SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                SQL = SQL + " AliquotaIpi, " + Chr(13)
                SQL = SQL + " ImpostoIpi, " + Chr(13)
                SQL = SQL + " IsentasIpi, " + Chr(13)
                SQL = SQL + " OutrasIpi, " + Chr(13)
                SQL = SQL + " Observacao) " + Chr(13)
                SQL = SQL + " VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblConsVendaPedido("Registro")) + ", " + Chr(13)                   'Registro
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                            'Empresa
                SQL = SQL + MSqlStr(TblConsVendaPedido("UsuarioCadastro")) + ", " + Chr(13)            'Usuario
                SQL = SQL + MSqlStr(TblConsVendaPedido("RegFiscal")) + ", " + Chr(13)                  'RegFiscal
                MascTip = "##/##/####": MascCpo = TblConsVendaPedido("DataPedido"): Mascara
                SQL = SQL + MascRetSql + ", " + Chr(13)                                                'DataEmissao
                If TblConsVendaPedido("Serie") <> "CT" Then
                    SQL = SQL + MSqlStr("NF") + ", " + Chr(13)                                         'Especie
                Else
                    SQL = SQL + MSqlStr("CT") + ", " + Chr(13)                                         'Especie
                End If
                SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoInicial
                SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoFinal
                If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                    If TblConsVendaPedido("Serie") <> "CT" Then
                        SQL = SQL + MSqlStr(TblConsVendaPedido("Serie")) + ", " + Chr(13)              'Serie
                    Else
                        SQL = SQL + MSqlStr("UN") + ", " + Chr(13)                                     'Serie
                    End If
                Else
                    SQL = SQL + MSqlStr("1") + ", " + Chr(13)                                          'Serie
                End If
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'SubSerie
                SQL = SQL + MSqlStr(TblConsVendaPedido("Destinatario")) + ", " + Chr(13)               'Destinatario
                SQL = SQL + MSqlStr(TblConsVendaPedido("TipoMovimento")) + ", " + Chr(13)              'TipoMovimento
                SQL = SQL + MSqlStr(TblConsVendaPedido("Decreto")) + ", " + Chr(13)                    'Decreto
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'NaturezaDip
                SQL = SQL + MSqlStr(Left(TblConsVendaPedido("Cfop"), 1) + "929") + ", " + Chr(13)      'Cfop
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Ciopi
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Referencia
                SQL = SQL + MSqlStr(TblConsVendaPedido("UF")) + ", " + Chr(13)                         'UF
                SQL = SQL + MSqlNum(TblConsVendaPedido("Contabil")) + ", " + Chr(13)                   'ValorContabil
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'BaseCalculoIcms
                SQL = SQL + MSqlNum(TblConsVendaPedido("Contabil")) + ", " + Chr(13)                   'ValorContabilNC
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'BaseCalculoIcmsNC
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'AliquotaIcms
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'ImpostoIcms
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'IsentasIcms
                SQL = SQL + MSqlNum(TblConsVendaPedido("Contabil")) + ", " + Chr(13)                   'OutrasIcms
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'IcmsST
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'Complemento
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'BaseCalculoIpi
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'AliquotaIpi
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'ImpostoIpi
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'IsentasIpi
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'OutrasIpi
                SQL = SQL + MSqlStr(" ") + ") "                                                        'Observacao
                AbreTabela.SqlSELECT (SQL)
            End If
            Set TblConsVendaPedidoFiscais = Nothing
            TblConsVendaPedido.MoveNext
        Wend
    End If
    Set TblConsVendaPedido = Nothing
    '****************************************************************************************************************************
    'ECFS
    '****************************************************************************************************************************
    Me.Caption = Titulo + "   ECFS ..."
    SQL = " SELECT Count(*)  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcf " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " CanceladoOk IS NULL" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " GerencialOk IS NULL" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa IN ("
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2))
    Next A
    SQL = SQL + " ) " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Data BETWEEN " + DatMinSql + " AND " + DatMaxSql
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Registro IN (SELECT Registro FROM VendaEcfFiscais)"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = TblCons(0) + 1
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT *  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcf " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " CanceladoOk IS NULL" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " GerencialOk IS NULL" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa IN ("
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2))
    Next A
    SQL = SQL + " ) " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Data BETWEEN " + DatMinSql + " AND " + DatMaxSql
    SQL = SQL + " AND Registro IN (SELECT Registro FROM VendaEcfFiscais)"
   'SQL = SQL + " AND Registro = 'XYZ'"  'TESTE NAO ENVIAR
    SQL = SQL + " ORDER BY Data, Registro " + Chr(13)
    Set TblConsVendaEcf = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsVendaEcf.EOF) Then
        TblConsVendaEcf.MoveFirst
        '************************************************************************************************************************
        While Not (TblConsVendaEcf.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " Aliquota , " + Chr(13)
            SQL = SQL + " IcmsBase + IcmsIsento + IcmsOutras  + IpiCredito AS Contabil " + " ," + Chr(13)
            SQL = SQL + " IcmsBase , " + Chr(13)
            SQL = SQL + " IcmsSt , " + Chr(13)
            SQL = SQL + " IcmsIsento , " + Chr(13)
            SQL = SQL + " IcmsOutras , " + Chr(13)
            SQL = SQL + " IcmsImposto , " + Chr(13)
            SQL = SQL + " IpiBase , " + Chr(13)
            SQL = SQL + " IpiIsento , " + Chr(13)
            SQL = SQL + " IpiOutras , " + Chr(13)
            SQL = SQL + " IpiCredito , " + Chr(13)
            SQL = SQL + " TipoMovimento , " + Chr(13)
            SQL = SQL + " Decreto , " + Chr(13)
            SQL = SQL + " Cfop   " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " VendaEcfFiscais " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Registro = " + MSqlStr(TblConsVendaEcf("Registro")) + Chr(13)
            Set TblConsVendaEcfFiscais = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsVendaEcfFiscais.EOF) Then
                TblConsVendaEcfFiscais.MoveFirst
                While Not (TblConsVendaEcfFiscais.EOF)
                    If Val(TblConsVendaEcfFiscais("Cfop")) >= 5000 Then
                        '********************************************************************************************************
                        SQL = " SELECT Cfop ,LivrosIcms , LivrosIpi FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TblConsVendaEcfFiscais("TipoMovimento"))
                        Set TblConsTipoMov = AbreTabela.SqlSELECT(SQL)
                        Ok = True
                        If IsNull(TblConsTipoMov("Cfop")) Then Ok = False
                        If Not (IsNull(TblConsTipoMov("Cfop"))) Then
                            If Left(TblConsTipoMov("Cfop"), 1) <> "S" Then Ok = False
                        End If
                        If IsNull(TblConsTipoMov("LivrosIcms")) Then Ok = False
                        '********************************************************************************************************
                        If Ok = True Then
                            SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivSaidaGia (" + Chr(13)
                            SQL = SQL + " Registro, " + Chr(13)
                            SQL = SQL + " Empresa, " + Chr(13)
                            SQL = SQL + " Usuario, " + Chr(13)
                            SQL = SQL + " RegFiscal, " + Chr(13)
                            SQL = SQL + " DataEmissao, " + Chr(13)
                            SQL = SQL + " Especie, " + Chr(13)
                            SQL = SQL + " NumeracaoInicial, " + Chr(13)
                            SQL = SQL + " NumeracaoFinal, " + Chr(13)
                            SQL = SQL + " Serie, " + Chr(13)
                            SQL = SQL + " SubSerie, " + Chr(13)
                            SQL = SQL + " Destinatario, " + Chr(13)
                            SQL = SQL + " TipoMovimento, " + Chr(13)
                            SQL = SQL + " Decreto, " + Chr(13)
                            SQL = SQL + " NaturezaDip, " + Chr(13)
                            SQL = SQL + " Cfop, " + Chr(13)
                            SQL = SQL + " Ciopi, " + Chr(13)
                            SQL = SQL + " Referencia, " + Chr(13)
                            SQL = SQL + " UF, " + Chr(13)
                            SQL = SQL + " ValorContabil, " + Chr(13)
                            SQL = SQL + " BaseCalculoIcms, " + Chr(13)
                            SQL = SQL + " ValorContabilNC, " + Chr(13)
                            SQL = SQL + " BaseCalculoIcmsNC, " + Chr(13)
                            SQL = SQL + " AliquotaIcms, " + Chr(13)
                            SQL = SQL + " ImpostoIcms, " + Chr(13)
                            SQL = SQL + " IsentasIcms, " + Chr(13)
                            SQL = SQL + " OutrasIcms, " + Chr(13)
                            SQL = SQL + " IcmsST, " + Chr(13)
                            SQL = SQL + " Complemento, " + Chr(13)
                            SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                            SQL = SQL + " AliquotaIpi, " + Chr(13)
                            SQL = SQL + " ImpostoIpi, " + Chr(13)
                            SQL = SQL + " IsentasIpi, " + Chr(13)
                            SQL = SQL + " OutrasIpi, " + Chr(13)
                            SQL = SQL + " Observacao) " + Chr(13)
                            SQL = SQL + " VALUES ( " + Chr(13)
                            SQL = SQL + MSqlStr(TblConsVendaEcf("Registro")) + ", " + Chr(13)                   'Registro
                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                         'Empresa
                            SQL = SQL + MSqlStr(TblConsVendaEcf("UsuarioCadastro")) + ", " + Chr(13)            'Usuario
                            SQL = SQL + MSqlStr(TblConsVendaEcf("RegFiscal")) + ", " + Chr(13)                  'RegFiscal
                            MascTip = "##/##/####": MascCpo = TblConsVendaEcf("Data"): Mascara
                            SQL = SQL + MascRetSql + ", " + Chr(13)                                             'DataEmissao
                            SQL = SQL + MSqlStr("MR") + ", " + Chr(13)                                          'Especie
                            SQL = SQL + MSqlStr(TblConsVendaEcf("Inicial")) + ", " + Chr(13)                    'NumeracaoInicial
                            SQL = SQL + MSqlStr(TblConsVendaEcf("Final")) + ", " + Chr(13)                      'NumeracaoFinal
                            SQL = SQL + MSqlStr(TblConsVendaEcf("Ecf")) + ", " + Chr(13)                        'Serie
                            SQL = SQL + MSqlStr(TblConsVendaEcf("Ecf")) + ", " + Chr(13)                        'SubSerie
                            SQL = SQL + MSqlStr(Destinatario) + ", " + Chr(13)                                  'Destinatario
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("TipoMovimento")) + ", " + Chr(13)       'TipoMovimento
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Decreto")) + ", " + Chr(13)             'Decreto
                            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                          'NaturezaDip
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Cfop")) + ", " + Chr(13)                'Cfop
                            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                          'Ciopi
                            Ref = ""
                            SQL = SQL + MSqlStr(Ref) + ", " + Chr(13)                                           'Referencia
                            SQL = SQL + MSqlStr(EmpresaUF) + ", " + Chr(13)                                     'UF
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Contabil")) + ", " + Chr(13)            'ValorContabil
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsBase")) + ", " + Chr(13)            'BaseCalculoIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Contabil")) + ", " + Chr(13)            'ValorContabilNC
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsBase")) + ", " + Chr(13)            'BaseCalculoIcmsNC
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Aliquota")) + ", " + Chr(13)            'AliquotaIcms
                            'Imposto = MVal(TblConsVendaEcfFiscais("IcmsBase")) * MVal(TblConsVendaEcfFiscais("Aliquota")) / 100
                            'Imposto = Int(Imposto * 100 + 0.5) / 100
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsImposto")) + ", " + Chr(13)         'ImpostoIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsIsento")) + ", " + Chr(13)          'IsentasIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsOutras")) + ", " + Chr(13)          'OutrasIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsSt")) + ", " + Chr(13)              'IcmsST
                            COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaEcfFiscais("IcmsOutras"))
                            SQL = SQL + MSqlNum(COMPLEMENTO) + ", " + Chr(13)                                   'Complemento
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IpiBase")) + ", " + Chr(13)             'BaseCalculoIpi
                            If TblConsVendaEcfFiscais("IpiBase") <> 0 Then
                                AliquotaIpi = TblConsVendaEcfFiscais("IpiCredito") / TblConsVendaEcfFiscais("IpiBase") * 100
                            Else
                                AliquotaIpi = 0
                            End If
                            SQL = SQL + MSqlNum(AliquotaIpi) + ", " + Chr(13)                                   'AliquotaIpi
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IpiCredito")) + ", " + Chr(13)          'ImpostoIpi
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IpiIsento")) + ", " + Chr(13)           'IsentasIpi
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IpiOutras")) + ", " + Chr(13)           'OutrasIpi
                            SQL = SQL + MSqlStr(" ") + ") "                                                     'Observacao
                            AbreTabela.SqlSELECT (SQL)
                        End If
                    End If
                    TblConsVendaEcfFiscais.MoveNext
                Wend
            End If
            Set TblConsVendaEcfFiscais = Nothing
            TblConsVendaEcf.MoveNext
        Wend
    End If
    Set TblConsVendaEcf = Nothing
    Termometro.Value = Termometro.Max
    '****************************************************************************************************************************
    'GEMS
    '****************************************************************************************************************************
    'GoTo 1000                                           ' DESMARQUE PARA TESTE"
    Me.Caption = Titulo + "   GEMS ..."
    SQL = " SELECT Count(*)  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "     EstGems," + Chr(13)
    SQL = SQL + "     EstGemsFiscais," + Chr(13)
    SQL = SQL + "     CadFornecedor," + Chr(13)
    SQL = SQL + "     Cep," + Chr(13)
    SQL = SQL + "     CadTipoMovimento" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + "     CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "     CadFornecedor.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + "     EstGems.Empresa IN ("
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2))
    Next A
    SQL = SQL + " ) " + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "     EstGems.EmpresaEntrada IN ("
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2))
    Next A
    SQL = SQL + " ) " + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "     EstGems.Data BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "     EstGems.Registro = EstGemsFiscais.Registro" + Chr(13)
    SQL = SQL + " AND EstGems.DocumentoEspecie IN (SELECT Codigo FROM CobDocTipo WHERE  Fiscal = 'X' )" + Chr(13)
    SQL = SQL + " AND EstGems.Cfop <> " + MSqlStr("9999") + Chr(13)
    SQL = SQL + " AND EstGems.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms =" + MSqlStr("X") + " )"
    SQL = SQL + " AND EstGemsFiscais.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
    SQL = SQL + " AND EstGemsFiscais.Cfop < " + MSqlStr("5000") + Chr(13)
    'SQL = SQL + " And EstGemsFiscais.Cfop <> '1202' " + Chr(13) 'Retirado para que todos os CFOPs dos Livros de Registros sejam enviados para GIA
    If ChkIndustria.Value = 1 Then
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SUBSTR(EstGemsFiscais.Cfop,2,3) NOT IN (" + MSqlStr("602") + "," + MSqlStr("949") + "," + MSqlStr("352") + ")"
    End If
    SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
    'SQL = SQL + " AND CadTipoMovimento.Cfop <> 'E202' " + Chr(13) 'Retirado para que todos os CFOPs dos Livros de Registros sejam enviados para GIA
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = TblCons(0) + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT EstGems.Registro," + Chr(13)
    SQL = SQL + "     EstGems.Empresa," + Chr(13)
    SQL = SQL + "     EstGems.PautaFiscal," + Chr(13)
    SQL = SQL + "     EstGems.ValorContabil AS ValorContabilGems," + Chr(13)
    SQL = SQL + "     EstGems.BaseIcms," + Chr(13)
    SQL = SQL + "     EstGems.Icms," + Chr(13)
    SQL = SQL + "     EstGems.UsuarioCadastro," + Chr(13)
    SQL = SQL + "     EstGems.RegFiscal," + Chr(13)
    SQL = SQL + "     EstGems.Data," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoData," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoEspecie," + Chr(13)
    SQL = SQL + "     EstGems.Documento," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoSerie," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoEmitente," + Chr(13)
    SQL = SQL + "     Cep.UF AS UF ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.Aliquota+NVL(EstGemsFiscais.AliquotaSimples,0) AS Aliquota ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsBase+NVL(EstGemsFiscais.IcmsBaseSimples,0)+EstGemsFiscais.IcmsIsento+EstGemsFiscais.IcmsOutras+EstGemsFiscais.IcmsSt+EstGemsFiscais.IpiCredito AS Contabil," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsBase AS IcmsBase," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsSt," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsIsento ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsOutras + NVL(EstGemsFiscais.IcmsBaseSimples,0) AS IcmsOutras," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiBase ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiIsento ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiOutras ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiCredito ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.TipoMovimento ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.Decreto ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.Cfop ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsImposto AS IcmsImposto" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "     EstGems," + Chr(13)
    SQL = SQL + "     EstGemsFiscais," + Chr(13)
    SQL = SQL + "     CadFornecedor," + Chr(13)
    SQL = SQL + "     Cep," + Chr(13)
    SQL = SQL + "     CadTipoMovimento" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + "     CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "     CadFornecedor.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + "     EstGems.Empresa IN ("
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2))
    Next A
    SQL = SQL + " ) " + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "     EstGems.EmpresaEntrada IN ("
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2))
    Next A
    SQL = SQL + " ) " + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "     EstGems.Data BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "     EstGems.Registro = EstGemsFiscais.Registro" + Chr(13)
    SQL = SQL + " AND SUBSTR(EstGems.Cfop,2,3) NOT IN ('605', '602')" + Chr(13)
    SQL = SQL + " AND EstGems.DocumentoEspecie IN (SELECT Codigo FROM CobDocTipo WHERE  Fiscal = 'X' )" + Chr(13)
    SQL = SQL + " AND EstGems.Cfop <> " + MSqlStr("9999") + Chr(13)
    SQL = SQL + " AND EstGems.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms =" + MSqlStr("X") + " )"
    SQL = SQL + " AND EstGemsFiscais.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
    SQL = SQL + " AND EstGemsFiscais.Cfop < " + MSqlStr("5000") + Chr(13)
    'SQL = SQL + " And EstGemsFiscais.Cfop <> '1202' " + Chr(13) 'Retirado para que todos os CFOPs dos Livros de Registros sejam enviados para GIA
    If ChkIndustria.Value = 1 Then
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SUBSTR(EstGemsFiscais.Cfop,2,3) NOT IN (" + MSqlStr("602") + "," + MSqlStr("949") + "," + MSqlStr("352") + ")"
    End If
    SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
   'SQL = SQL + " AND CadTipoMovimento.Cfop <> 'E202' " + Chr(13) 'Retirado para que todos os CFOPs dos Livros de Registros sejam enviados para GIA
   'SQL = SQL + " AND EstGems.Registro = '0100000000870672'" + Chr(13)               '        <<<<------ PARA TESTE DESMARQUE
    SQL = SQL + " ORDER BY EstGems.Data, EstGems.Registro" + Chr(13)
    Set TblConsEstgems = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsEstgems.EOF) Then
        TblConsEstgems.MoveFirst
        '************************************************************************************************************************
        While Not (TblConsEstgems.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Me.Caption = "Analisando GEMS : " + TblConsEstgems("Registro") + " ..."
            SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivEntradaGia (" + Chr(13)
            SQL = SQL + " Registro, " + Chr(13)
            SQL = SQL + " Empresa, " + Chr(13)
            SQL = SQL + " Usuario, " + Chr(13)
            SQL = SQL + " RegFiscal, " + Chr(13)
            SQL = SQL + " DataEntrada, " + Chr(13)
            SQL = SQL + " DataEmissao, " + Chr(13)
            SQL = SQL + " Especie, " + Chr(13)
            SQL = SQL + " Numeracao, " + Chr(13)
            SQL = SQL + " Serie, " + Chr(13)
            SQL = SQL + " Fornecedor, " + Chr(13)
            SQL = SQL + " TipoMovimento, " + Chr(13)
            SQL = SQL + " Decreto, " + Chr(13)
            SQL = SQL + " NaturezaDip, " + Chr(13)
            SQL = SQL + " Cfop, " + Chr(13)
            SQL = SQL + " Ciopi, " + Chr(13)
            SQL = SQL + " Referencia, " + Chr(13)
            SQL = SQL + " UF, " + Chr(13)
            SQL = SQL + " ValorContabil, " + Chr(13)
            SQL = SQL + " ValorContabilNC, " + Chr(13)
            SQL = SQL + " PautaFiscal, " + Chr(13)
            SQL = SQL + " IcmsOperacao, " + Chr(13)
            SQL = SQL + " IcmsOperacao1, " + Chr(13)
            SQL = SQL + " IcmsOperacao2, " + Chr(13)
            SQL = SQL + " IcmsOperacao3, " + Chr(13)
            SQL = SQL + " TipoTributacaoIcms, " + Chr(13)
            SQL = SQL + " BaseCalculoIcms, " + Chr(13)
            SQL = SQL + " BaseCalculoIcmsNC, " + Chr(13)
            SQL = SQL + " AliquotaIcms, " + Chr(13)
            SQL = SQL + " ImpostoIcms, " + Chr(13)
            SQL = SQL + " IsentasIcms, " + Chr(13)
            SQL = SQL + " OutrasIcms, " + Chr(13)
            SQL = SQL + " IcmsST, " + Chr(13)
            SQL = SQL + " Complemento, " + Chr(13)
            SQL = SQL + " IpiOperacao, " + Chr(13)
            SQL = SQL + " IpiOperacao1, " + Chr(13)
            SQL = SQL + " IpiOperacao2, " + Chr(13)
            SQL = SQL + " IpiOperacao3, " + Chr(13)
            SQL = SQL + " TipoTributacaoIpi, " + Chr(13)
            SQL = SQL + " BaseCalculoIpi, " + Chr(13)
            SQL = SQL + " AliquotaIpi, " + Chr(13)
            SQL = SQL + " ImpostoIpi, " + Chr(13)
            SQL = SQL + " IsentasIpi, " + Chr(13)
            SQL = SQL + " OutrasIpi, " + Chr(13)
            SQL = SQL + " Observacao) " + Chr(13)
            SQL = SQL + " VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(TblConsEstgems("Registro")) + ", " + Chr(13)                      'Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                           'Empresa
            SQL = SQL + MSqlStr(MNull(TblConsEstgems("UsuarioCadastro"))) + ", " + Chr(13)        'Usuario
            SQL = SQL + MSqlStr(TblConsEstgems("RegFiscal")) + ", " + Chr(13)                     'RegFiscal
            MascTip = "##/##/####": MascCpo = TblConsEstgems("Data"): Mascara
            SQL = SQL + MascRetSql + ", " + Chr(13)                                               'DataEntrada
            MascTip = "##/##/####": MascCpo = TblConsEstgems("DocumentoData"): Mascara
            SQL = SQL + MascRetSql + ", " + Chr(13)                                               'DataEmissao
            SQL = SQL + MSqlStr(TblConsEstgems("DocumentoEspecie")) + ", " + Chr(13)              'Especie
            SQL = SQL + MSqlStr(Right(Trim(TblConsEstgems("Documento")), 6)) + ", " + Chr(13)     'Numeracao
            If Not (IsNull(TblConsEstgems("DocumentoSerie"))) Then
                SQL = SQL + MSqlStr(TblConsEstgems("DocumentoSerie")) + ", " + Chr(13)            'Serie
            Else
                SQL = SQL + MSqlStr("") + ", " + Chr(13)                                          'Serie
            End If
            SQL = SQL + MSqlStr(TblConsEstgems("DocumentoEmitente")) + ", " + Chr(13)             'Fornecedor
            SQL = SQL + MSqlStr(TblConsEstgems("TipoMovimento")) + ", " + Chr(13)                 'TipoMovimento
            SQL = SQL + MSqlStr(TblConsEstgems("Decreto")) + ", " + Chr(13)                       'Decreto
            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                            'NaturezaDip
            SQL = SQL + MSqlStr(TblConsEstgems("Cfop")) + ", " + Chr(13)                          'Cfop
            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                            'Ciopi
            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                            'Referencia
            SQL = SQL + MSqlStr(TblConsEstgems("UF")) + ", " + Chr(13)                            'UF
            '********************************************************************************************************************
            If TblConsEstgems("PautaFiscal") <> 0 And TblConsEstgems("BaseIcms") <> 0 Then
                Pauta = TblConsEstgems("PautaFiscal") - TblConsEstgems("BaseIcms")
            Else
                Pauta = 0
            End If
            SQL = SQL + MSqlNum(TblConsEstgems("Contabil") - Pauta) + ", " + Chr(13)              'ValorContabil
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'ValorContabilNC
            '********************************************************************************************************************
            SQL = SQL + MSqlNum(TblConsEstgems("PautaFiscal")) + ", " + Chr(13)                   'PautaFiscal
            '********************************************************************************************************************
            TotOperacao = TblConsEstgems("IcmsBase") + TblConsEstgems("IcmsOutras") + TblConsEstgems("IcmsIsento")
            SQL = SQL + MSqlNum(TotOperacao) + ", " + Chr(13)                                     'IcmsOperacao
            If MVal(TblConsEstgems("IcmsOutras")) <> 0 Or TotOperacao = 0 Then
                Tip = "3"
            End If
            If MVal(TblConsEstgems("IcmsIsento")) <> 0 Then
                Tip = "2"
            End If
            If MVal(TblConsEstgems("IcmsBase")) <> 0 Then
                Tip = "1"
            End If
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsBase") - Pauta) + ", " + Chr(13)              'IcmsOperacao1
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsIsento")) + ", " + Chr(13)                    'IcmsOperacao2
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsOutras")) + ", " + Chr(13)                    'IcmsOperacao3
            SQL = SQL + MSqlStr(Tip) + ", " + Chr(13)                                             'TipoTributacaoIcms
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsBase") - Pauta) + ", " + Chr(13)              'BaseCalculoIcms
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'BaseCalculoIcmsNC
            SQL = SQL + MSqlNum(TblConsEstgems("Aliquota")) + ", " + Chr(13)                      'AliquotaIcms
            'Imposto = MVal(TblConsEstGems("IcmsBase")) * MVal(TblConsEstGems("Aliquota")) / 100
            'Imposto = Int(Imposto * 100 + 0.5) / 100
            Imposto = TblConsEstgems("IcmsImposto")
            If Right(TblConsEstgems("Cfop"), 3) = "604" Then Imposto = TblConsEstgems("Icms")
            If TblConsEstgems("Icms") <> 0 And TblConsEstgems("Contabil") = 0 Then Imposto = TblConsEstgems("Icms")
            SQL = SQL + MSqlNum(Imposto) + ", " + Chr(13)                                         'ImpostoIcms
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsIsento")) + ", " + Chr(13)                    'IsentasIcms
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsOutras")) + ", " + Chr(13)                    'OutrasIcms
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsSt")) + ", " + Chr(13)                        'IcmsST
            COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsEstgems("IcmsOutras"))
            SQL = SQL + MSqlNum(COMPLEMENTO) + ", " + Chr(13)                                     'Complemento
            TotOperacao = TblConsEstgems("IpiBase") + TblConsEstgems("IpiOutras") + TblConsEstgems("IpiIsento")
            SQL = SQL + MSqlNum(TotOperacao) + ", " + Chr(13)                                     'IpiOperacao
            If MVal(TblConsEstgems("IpiOutras")) <> 0 Or TotOperacao = 0 Then
                Tip = "3"
            End If
            If MVal(TblConsEstgems("IpiIsento")) <> 0 Then
                Tip = "2"
            End If
            If MVal(TblConsEstgems("IpiBase")) <> 0 Then
                Tip = "1"
            End If
            SQL = SQL + MSqlNum(TblConsEstgems("IpiBase")) + ", " + Chr(13)                       'IpiOperacao1
            SQL = SQL + MSqlNum(TblConsEstgems("IpiIsento")) + ", " + Chr(13)                     'IpiOperacao2
            SQL = SQL + MSqlNum(TblConsEstgems("IpiOutras")) + ", " + Chr(13)                     'IpiOperacao3
            SQL = SQL + MSqlStr(Tip) + ", " + Chr(13)                                             'TipoTributacaoIpi
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'BaseCalculoIpi
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'AliquotaIpi
           'SQL = SQL + MSqlNum(TblConsEstgems("IpiCredito")) + ", " + Chr(13)                    'ImpostoIpi
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'IsentasIpi
           'SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'OutrasIpi
            SQL = SQL + MSqlNum(TblConsEstgems("IpiCredito")) + ", " + Chr(13)
            SQL = SQL + MSqlStr(" ") + ") "                                                       'Observacao
            AbreTabela.SqlSELECT (SQL)
            TblConsEstgems.MoveNext
        Wend
    End If
    Set TblConsEstgems = Nothing
1000
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Max
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Termometro.Visible = False
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CmdFiltrar.Visible = False
    CmdImpOk.Visible = True
    CmdValidar.Visible = False
    '****************************************************************************************************************************
    CmdFiltrar.Enabled = True
    '****************************************************************************************************************************
    CmdImpOK_Click
End Sub
Private Sub GiaSaidas()
    Screen.MousePointer = 0
    Termometro.Visible = False
End Sub
Private Sub CmdValidar_Click()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    CmdValidar.Enabled = False
    '****************************************************************************************************************************
    Dim Linha As String
    ArqTxt = PastaLinner + "GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".TXT"
    ArqTmp = PastaLinner + "GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".TMP"
    ArqTem = PastaLinner + "GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".TEM"
    ArqPrf = TxtCaminho + "GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".PRF"
    ArqMor = TxtCaminho + "GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".P" + TblWorkEmp("Empresa")
    If ArquivExiste(ArqPrf) Then Kill ArqPrf
'    Set Chamada = CreateObject("Wscript.Shell")
'    Sort = "F:\UTIL\SORTCOM I 1000 CR-DELIM ; S " + ArqTxt + ";O " + ArqTmp + " ;K 1,27 DES;P0;G"
'    Chamada.Run Sort, 0, 1
'    Set Chamada = Nothing
    '****************************************************************************************************************************
    ArqOrigem = ArqTxt
    ArqDestino = ArqTmp
    If ChkSort64.Value = 1 Then
        Sort64 ArqOrigem, ArqDestino, "K 1,27 DES"
    Else
        Sorting ArqOrigem, ArqDestino, "K 1,27 DES"
    End If
    '****************************************************************************************************************************
    Open ArqTmp For Input As #1
    Open ArqTem For Output As #2
    Reg05% = 0: Reg10% = 0: Reg14% = 0: Reg18% = 0: Reg20% = 0: Reg25% = 0:  Reg31% = 0
    While Not (EOF(1))
        Line Input #1, Linha
        If Mid$(Linha, 22, 2) = "01" And EntraOk% = 0 Then
            Linha = Left$(Linha, InStr(Linha, "????") - 1)
            Linha = Linha + Right$("0000" + Mid$(Str$(Reg05%), 2, 4), 4)
            Reg05% = 0
            Reg10% = 0
            Reg14% = 0
            Reg18% = 0
            Reg20% = 0
            Reg25% = 0
            Reg31% = 0
            EntraOk% = 1
            Print #2, Linha
            GoTo 10000
        End If
        If Mid$(Linha, 22, 2) = "05" Then
            Reg05% = Reg05% + 1
            Linha = Left$(Linha, InStr(Linha, "????") - 1)
            Linha = Linha + Right$("0000" + Mid$(Str$(Reg10%), 2, 4), 4)
            Linha = Linha + Right$("0000" + Mid$(Str$(Reg20%), 2, 4), 4)
            Linha = Linha + Right$("0000" + Mid$(Str$(Reg30%), 2, 4), 4)
            Linha = Linha + Right$("0000" + Mid$(Str$(Reg31%), 2, 4), 4)
            Reg10% = 0
            Reg14% = 0
            Reg18% = 0
            Reg20% = 0
            Reg25% = 0
            Reg31% = 0
        End If
        If Mid$(Linha, 22, 2) = "10" Then
            Reg10% = Reg10% + 1
            Linha = Left(Linha, InStr(Linha, "????") - 1) + Right("0000" + Mid(Str(Reg14%), 2, 4), 4)
            Reg14% = 0
            Reg18% = 0
            'Reg20% = 0
            'Reg25% = 0
        End If
        If Mid$(Linha, 22, 2) = "14" Then
            Reg14% = Reg14% + 1
            If Reg18% <> 0 Then
                Linha = Left$(Linha, InStr(Linha, "@") - 1) + "1" + Right$("0000" + Mid$(Str$(Reg18%), 2, 4), 4)
            Else
                Linha = Left$(Linha, InStr(Linha, "@") - 1) + "0" + Right$("0000" + Mid$(Str$(Reg18%), 2, 4), 4)
            End If
            Reg18% = 0
            'Reg20% = 0
            'Reg25% = 0
        End If
        If Mid$(Linha, 22, 2) = "18" Then Reg18% = Reg18% + 1
        If Mid$(Linha, 22, 2) = "20" Then
            Reg20% = Reg20% + 1
            Linha = Left$(Linha, InStr(Linha, "????") - 1) + Right$("0000" + Mid$(Str$(Reg25%), 2, 4), 4) + "0000" + "0000" + "0000"
            Reg25% = 0
        End If
        If Mid$(Linha, 22, 2) = "25" Then Reg25% = Reg25% + 1
        If Mid$(Linha, 27, 2) = "30" Then
            Linha = Linha
            Reg14% = 0
            Reg18% = 0
            'Reg20% = 0
            'Reg25% = 0
        End If
        If Mid$(Linha, 22, 2) = "31" Then Reg31% = Reg31% + 1
        Print #2, Linha
    Wend
10000
    Close
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
'    Set Chamada = CreateObject("Wscript.Shell")
'    Sort = "F:\UTIL\SORTCOM I 1000 CR-DELIM ; S " + ArqTem + ";O " + ArqTmp + " ;K 1,27;P0;G"
'    Chamada.Run Sort, 0, 1
'    Set Chamada = Nothing
    '****************************************************************************************************************************
    ArqOrigem = ArqTem
    ArqDestino = ArqTmp
    If ChkSort64.Value = 1 Then
       Sort64 ArqOrigem, ArqDestino, "K 1,27"
    Else
       Sorting ArqOrigem, ArqDestino, "K 1,27"
    End If
    '****************************************************************************************************************************
    Open ArqPrf For Output As #2
    Open ArqTmp For Input As #1
    While Not (EOF(1))
        Line Input #1, Linha
        If Len(Linha) = 50 Then
            If (Mid(Linha, 22, 2) = 25) Then
                Print #2, Mid$(Linha, 22)
            Else
                Print #2, Mid$(Linha, 27)
            End If
        Else
            Print #2, Mid$(Linha, 22)
        End If
    Wend
    Close
    Set Chamada = CreateObject("Wscript.Shell")
    Chamada.Run "NotePad " + ArqPrf, 1, 0
    Set Chamada = Nothing
    If ArquivExiste(ArqMor) Then Kill ArqMor
    FileCopy ArqPrf, ArqMor
    Kill ArqTmp
    Kill ArqTem
    '****************************************************************************************************************************
    CmdFiltrar.Visible = True
    CmdImpOk.Visible = False
    CmdValidar.Visible = False
    '****************************************************************************************************************************
    CmdValidar.Enabled = True
    '****************************************************************************************************************************
    Unload Me
End Sub
Private Sub CmdTeste_Click()
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox UCase("Selecione pelo menos uma Empresa"), vbCritical, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    Titulo = Me.Caption
    Me.Caption = "AGUARDE ANALISANDO... ": DoEvents
    Screen.MousePointer = vbHourglass
    Arq = PastaLinner + "GIA_INCONSISTENCIA.TXT"
    Open Arq For Output As #1
    '----------------------------------------------------------------------------
    Print #1, "INCONSISTÊNCIAS ENCONTRADAS "
    Print #1,
    '----------------------------------------------------------------------------
    '******************** NOTAS DE ENTRADA COM ST DESTACADO COM CFOP QUE NÃO DESTACA, CORREÇÃO ********************
    '----------------------------------------------------------------------------
    SQL = " SELECT E.Empresa, E.Registro, E.Data, E.Documento, F.IcmsSt, F.Cfop, E.ValorTotal, E.TipoMovimento" + Chr(13)
    SQL = SQL + " FROM Estgems         E" + Chr(13)
    SQL = SQL + "      ,EstgemsFiscais F" + Chr(13)
    SQL = SQL + " WHERE E.Data BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + "   AND E.Empresa = " + MSqlStr(Left(ListaEmpresaSelecionado.List(0), 2)) + Chr(13)
    SQL = SQL + "   AND E.Registro = F.Registro" + Chr(13)
    SQL = SQL + "   AND F.IcmsSt > 0" + Chr(13)
    SQL = SQL + "   AND E.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + "   AND F.Cfop NOT IN ('1360','1401','1403','1405','1406','1407','1408'" + Chr(13)
    SQL = SQL + "                      ,'1409','1410','1411','1414','1415','1651','1652'" + Chr(13)
    SQL = SQL + "                      ,'1653','1658','1659','1660','1661','1662','1663'" + Chr(13)
    SQL = SQL + "                      ,'1664','1933','1902','1906','1911','1917','1921'" + Chr(13)
    SQL = SQL + "                      ,'1908','1905','1910','1912','1920','1922','1904'" + Chr(13)
    SQL = SQL + "                      ,'1916','1949','1900','1901','1903','1907','1909'" + Chr(13)
    SQL = SQL + "                      ,'1913','1914','1915','1918','1919','1923','1924'" + Chr(13)
    SQL = SQL + "                      ,'1925','1926','1931','1932','1934','2401','2403'" + Chr(13)
    SQL = SQL + "                      ,'2406','2407','2408','2409','2410','2411','2414'" + Chr(13)
    SQL = SQL + "                      ,'2415','2651','2652','2653','2658','2659','2660'" + Chr(13)
    SQL = SQL + "                      ,'2661','2662','2663','2664','2900','2901','2905'" + Chr(13)
    SQL = SQL + "                      ,'2906','2907','2909','2913','2914','2915','2917'" + Chr(13)
    SQL = SQL + "                      ,'2918','2919','2920','2921','2923','2924','2925'" + Chr(13)
    SQL = SQL + "                      ,'2933','2908','2903','2912','2916','2949','2902'" + Chr(13)
    SQL = SQL + "                      ,'2911','2904','2910','2922','2931','2932','2934')" + Chr(13)
    SQL = SQL + "  Order By E.Documento, E.Data"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Print #1, "MOVIMENTAÇÕES DE ENTRADAS..."
        Print #1,
        Print #1, "Nota       Empresa  Data        TipoMovimento  CFOP  ValorIcmsST  ValorTotalNota  "
        Print #1, "------------------------------------------------------------------------------------------------------"
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Print #1, Left(TblCons("Documento") + Space(11), 11);
            Print #1, Left(TblCons("Empresa") + Space(9), 9);
            Print #1, Left(PFormat(TblCons("Data"), "##/##/####") + Space(10), 12);
            Print #1, Left(TblCons("TipoMovimento") + Space(15), 15);
            Print #1, Left(TblCons("CFOP") + Space(6), 6);
            Print #1, Left(Trim(PFormat(TblCons("IcmsSt"), "9999#,##")) + Space(13), 13);
            Print #1, Left(Trim(PFormat(TblCons("ValorTotal"), "9999#,##")) + Space(15), 15)
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1, "OCORRÊNCIA: NOTAS COM ICMS ST DESTACADO COM CFOP QUE NÃO DEVEM SER DESTACADO!!! É NECESSARIO CORREÇÃO."
        Print #1, "------------------------------------------------------------------------------------------------------"
        Print #1,
    End If
    Set TblCons = Nothing
    '----------------------------------------------------------------------------
    '******************** NOTAS DE ENTRADA FORA DO ESTADO COM FORNECEDOR DENTRO DO ESTADO, CORREÇÃO ********************
    '----------------------------------------------------------------------------
    SQL = " SELECT E.Registro," + Chr(13)
    SQL = SQL + "  E.Empresa," + Chr(13)
    SQL = SQL + "  E.Documento," + Chr(13)
    SQL = SQL + "  F.Cfop," + Chr(13)
    SQL = SQL + "  E.Data," + Chr(13)
    SQL = SQL + "  E.TipoMovimento," + Chr(13)
    SQL = SQL + "  C.UF," + Chr(13)
    SQL = SQL + "  FO.Cep AS CepFornecedor," + Chr(13)
    SQL = SQL + "  E.DocumentoEmitente," + Chr(13)
    SQL = SQL + "  PE.Pessoas," + Chr(13)
    SQL = SQL + "  FO.Razao" + Chr(13)
    SQL = SQL + " FROM Estgems        E," + Chr(13)
    SQL = SQL + "      EstgemsFiscais F," + Chr(13)
    SQL = SQL + "      CadFornecedor  FO," + Chr(13)
    SQL = SQL + "      CodPessoas     PE," + Chr(13)
    SQL = SQL + "      Cep C" + Chr(13)
    SQL = SQL + " WHERE E.Registro IN" + Chr(13)
    SQL = SQL + "           (SELECT Registro" + Chr(13)
    SQL = SQL + "              From EstgemsFiscais" + Chr(13)
    SQL = SQL + "             WHERE Registro IN" + Chr(13)
    SQL = SQL + "                   (SELECT Registro" + Chr(13)
    SQL = SQL + "                      From Estgems" + Chr(13)
    SQL = SQL + "                     WHERE Data BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + "                       AND Empresa = " + MSqlStr(Left(ListaEmpresaSelecionado.List(0), 2)) + Chr(13)
    SQL = SQL + "                       AND DocumentoEmitente IN" + Chr(13)
    SQL = SQL + "                                 (SELECT Codigo" + Chr(13)
    SQL = SQL + "                                    FROM CadFornecedor" + Chr(13)
    SQL = SQL + "                                   WHERE Cep IN (SELECT Codigo FROM Cep WHERE UF = 'SP'))))" + Chr(13)
    SQL = SQL + "   AND F.Cfop >= '2000'" + Chr(13)
    SQL = SQL + "   AND F.Cfop < '5000'" + Chr(13)
    SQL = SQL + "   AND E.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + "   AND FO.Cep = C.Codigo" + Chr(13)
    SQL = SQL + "   AND FO.Codigo = E.DocumentoEmitente" + Chr(13)
    SQL = SQL + "   AND PE.Codigo = FO.Codigo" + Chr(13)
    SQL = SQL + "   AND PE.Tipo = 'FOR'" + Chr(13)
    SQL = SQL + "   AND E.Registro = F.Registro" + Chr(13)
    SQL = SQL + " Order By E.Documento, E.Data" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Print #1, "MOVIMENTAÇÕES DE ENTRADAS..."
        Print #1,
        Print #1, "Nota       Empresa  Data        TipoMovimento  CFOP  For_linner  For_superus    UF  CepFornecedor  Razao                                          "
        Print #1, "--------------------------------------------------------------------------------------------------------------------------------------------------"
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Print #1, Left(TblCons("Documento") + Space(11), 11);
            Print #1, Left(TblCons("Empresa") + Space(9), 9);
            Print #1, Left(PFormat(TblCons("Data"), "##/##/####") + Space(10), 12);
            Print #1, Left(TblCons("TipoMovimento") + Space(15), 15);
            Print #1, Left(TblCons("CFOP") + Space(6), 6);
            Print #1, Left(TblCons("DocumentoEmitente") + Space(12), 12);
            Print #1, Left(CStr(TblCons("Pessoas")) + Space(15), 15);
            Print #1, Left(TblCons("Uf") + Space(4), 4);
            Print #1, Left(TblCons("CepFornecedor") + Space(15), 15);
            Print #1, Left(TblCons("Razao") + Space(47), 47)
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1, "OCORRÊNCIA: NOTAS FORA DO ESTADO COM FORNECEDOR DENTRO DO ESTADO, REVISE OS CADASTROS DO FORNECEDOR E CEP!!! É NECESSARIO CORREÇÃO."
        Print #1, "-------------------------------------------------------------------------------------------------------------------------------------------------"
        Print #1,
    End If
    Set TblCons = Nothing
    '----------------------------------------------------------------------------
    '******************** NOTAS DE FATURAMENTO FORA DO ESTADO COM DESTINATARIO DENTRO DO ESTADO, CORREÇÃO ********************
    '----------------------------------------------------------------------------
    SQL = " SELECT V.Registro," + Chr(13)
    SQL = SQL + "  V.Empresa," + Chr(13)
    SQL = SQL + "  V.Nota," + Chr(13)
    SQL = SQL + "  F.Cfop," + Chr(13)
    SQL = SQL + "  V.DataPedido," + Chr(13)
    SQL = SQL + "  V.TipoMovimento," + Chr(13)
    SQL = SQL + "  CE.Uf," + Chr(13)
    SQL = SQL + "  D.Cep AS CepDestinatario," + Chr(13)
    SQL = SQL + "  V.Destinatario," + Chr(13)
    SQL = SQL + "  C.Pessoas," + Chr(13)
    SQL = SQL + "  D.Nome" + Chr(13)
    SQL = SQL + " FROM VendaPedido        V," + Chr(13)
    SQL = SQL + "      VendaPedidoFiscais F," + Chr(13)
    SQL = SQL + "      CadDestinatario    D," + Chr(13)
    SQL = SQL + "      CodPessoas         C," + Chr(13)
    SQL = SQL + "      Cep                CE" + Chr(13)
    SQL = SQL + " WHERE V.Registro IN" + Chr(13)
    SQL = SQL + "         (SELECT Registro" + Chr(13)
    SQL = SQL + "            From VendaPedido" + Chr(13)
    SQL = SQL + "           WHERE DataPedido BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + "             AND Empresa = " + MSqlStr(Left(ListaEmpresaSelecionado.List(0), 2)) + Chr(13)
    SQL = SQL + "             AND Destinatario IN" + Chr(13)
    SQL = SQL + "                    (SELECT Codigo" + Chr(13)
    SQL = SQL + "                       FROM CadDestinatario" + Chr(13)
    SQL = SQL + "                      WHERE Cep IN (SELECT Codigo FROM Cep WHERE UF = 'SP')))" + Chr(13)
    SQL = SQL + "  AND V.Registro = F.Registro" + Chr(13)
    SQL = SQL + "  AND V.DestINatario = D.Codigo" + Chr(13)
    SQL = SQL + "  AND C.Codigo = V.Destinatario" + Chr(13)
    SQL = SQL + "  AND C.Codigo = D.Codigo" + Chr(13)
    SQL = SQL + "  AND V.Tipomovimento IN" + Chr(13)
    SQL = SQL + "           (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + "  AND D.Cep = CE.Codigo" + Chr(13)
    SQL = SQL + "  AND C.Tipo = 'DES'" + Chr(13)
    SQL = SQL + "  AND F.Cfop >= '6000'" + Chr(13)
    SQL = SQL + "  AND F.Cfop < '8000'" + Chr(13)
    SQL = SQL + " Order By V.Nota, V.DataPedido" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Print #1, "MOVIMENTAÇÕES DE FATURAMENTO..."
        Print #1,
        Print #1, "Nota       Empresa  Data        TipoMovimento  CFOP  Cli_linner  Cli_superus    UF  CepCliente  Nome                                          "
        Print #1, "--------------------------------------------------------------------------------------------------------------------------------------------------"
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Print #1, Left(TblCons("Nota") + Space(11), 11);
            Print #1, Left(TblCons("Empresa") + Space(9), 9);
            Print #1, Left(PFormat(TblCons("DataPedido"), "##/##/####") + Space(10), 12);
            Print #1, Left(TblCons("TipoMovimento") + Space(15), 15);
            Print #1, Left(TblCons("CFOP") + Space(6), 6);
            Print #1, Left(TblCons("Destinatario") + Space(12), 12);
            Print #1, Left(CStr(TblCons("Pessoas")) + Space(15), 15);
            Print #1, Left(TblCons("Uf") + Space(4), 4);
            Print #1, Left(TblCons("CepDestinatario") + Space(12), 12);
            Print #1, Left(TblCons("Nome") + Space(46), 46)
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1, "OCORRÊNCIA: NOTAS FORA DO ESTADO COM CLIENTE DENTRO DO ESTADO, REVISE OS CADASTROS DO CLIENTE E CEP!!! É NECESSARIO CORREÇÃO."
        Print #1, "-------------------------------------------------------------------------------------------------------------------------------------------------"
        Print #1,
    End If
    Set TblCons = Nothing
    Print #1, "OBS: ERROS ENCONTRADOS NÃO SÃO TODOS, SÃO APENAS OS QUE OCORREM COM MAIOR FREQUÊNCIA."
    Close
    Me.Caption = Titulo
    Screen.MousePointer = 0
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub TxtSdoCredor_GotFocus()
    TxtSdoCredor.SelStart = 0
    TxtSdoCredor.SelLength = Len(TxtSdoCredor)
    TxtSdoCredor.BackColor = &H80000016
End Sub
Private Sub TxtSdoCredor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSdoCredor_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSdoCredor_LostFocus()
    TxtSdoCredor.BackColor = &H80000005
    If Len(TxtSdoCredor) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSdoCredor: Mascara: TxtSdoCredor = MascRet
    End If
End Sub
Private Sub TxtSdoCredorST_GotFocus()
    TxtSdoCredorST.SelStart = 0
    TxtSdoCredorST.SelLength = Len(TxtSdoCredorST)
    TxtSdoCredorST.BackColor = &H80000016
End Sub
Private Sub TxtSdoCredorST_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSdoCredorST_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSdoCredorST_LostFocus()
    TxtSdoCredorST.BackColor = &H80000005
    If Len(TxtSdoCredorST) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSdoCredorST: Mascara: TxtSdoCredorST = MascRet
    End If
End Sub
Private Sub TxtPreEstimativa_GotFocus()
    TxtPreEstimativa.SelStart = 0
    TxtPreEstimativa.SelLength = Len(TxtPreEstimativa)
    TxtPreEstimativa.BackColor = &H80000016
End Sub
Private Sub TxtPreEstimativa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPreEstimativa_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPreEstimativa_LostFocus()
    TxtPreEstimativa.BackColor = &H80000005
    If Len(TxtPreEstimativa) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtPreEstimativa: Mascara: TxtPreEstimativa = MascRet
    End If
End Sub
Private Sub TxtCaminho_GotFocus()
    TxtCaminho = UCase(TxtCaminho)
    TxtCaminho.SelStart = 0
    TxtCaminho.SelLength = Len(TxtCaminho)
    TxtCaminho.BackColor = &H80000016
End Sub
Private Sub TxtCaminho_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCaminho_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCaminho_LostFocus()
    TxtCaminho.BackColor = &H80000005
    Arq = TxtCaminho + "GIACAM.TXT"
    Open Arq For Output As #1
    Print #1, TxtCaminho
    Close #1
End Sub
Private Sub CmdBusCam_Click()
    FocoPoint = True
    Set Foco = Me.TxtCaminho
    FrmCaminho.Show
End Sub
Private Sub CmdRel_Click()
    '****************************************************************************************************************************
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox "Seleciona a empresa ...", vbExclamation, "Atenção !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '******************************************************************************************************************
    Screen.MousePointer = vbHourglass
    Titulo = Me.Caption
    '*****************************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivRelDipamB" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivRelDipamB  AS" + Chr(13)
    SQL = SQL + " SELECT E.Empresa," + Chr(13)
    SQL = SQL + "  E.Documento," + Chr(13)
    SQL = SQL + "  E.Data," + Chr(13)
    SQL = SQL + "  E.ValorTotal," + Chr(13)
    SQL = SQL + "  SUM(F.Icmsbase + F.Icmsoutras + F.Icmsisento) AS ValorContabil," + Chr(13)
    SQL = SQL + "  C.Codigo," + Chr(13)
    SQL = SQL + "  C.Nome AS Fornecedor," + Chr(13)
    SQL = SQL + "  M.Nome" + Chr(13)
    SQL = SQL + " FROM EstGems        E," + Chr(13)
    SQL = SQL + "      EstgemsFiscais F," + Chr(13)
    SQL = SQL + "      CadMunicipio   M," + Chr(13)
    SQL = SQL + "      Cadfornecedor  C " + Chr(13)
    SQL = SQL + " WHERE E.Data BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + "   AND E.Empresa = " + MSqlStr(Left(ListaEmpresaSelecionado.List(0), 2)) + Chr(13)
    SQL = SQL + "   AND E.DocumentoEmitente = C.Codigo" + Chr(13)
    SQL = SQL + "   AND E.Registro = F.Registro" + Chr(13)
    SQL = SQL + "   AND C.Codmunicipio = REPLACE(M.Codigo, '-', '')" + Chr(13)
    SQL = SQL + "   AND SUBSTR(F.Cfop, 1, 1) = '1'" + Chr(13)
    SQL = SQL + "   AND E.ProprioTerceiros = 'P'" + Chr(13)
    SQL = SQL + "   AND SUBSTR(E.RegFiscal, 2, 1) = 'U'" + Chr(13)
    SQL = SQL + " GROUP BY E.Empresa," + Chr(13)
    SQL = SQL + "          E.Documento," + Chr(13)
    SQL = SQL + "          E.Data," + Chr(13)
    SQL = SQL + "          E.ValorTotal," + Chr(13)
    SQL = SQL + "          C.Codigo," + Chr(13)
    SQL = SQL + "          C.Nome," + Chr(13)
    SQL = SQL + "          M.Nome" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivRelDipamBTot" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivRelDipamBTot  AS" + Chr(13)
    SQL = SQL + " SELECT E.Empresa," + Chr(13)
    SQL = SQL + "        SUM(F.IcmsBase + F.IcmsOutras + F.IcmsIsento + F.IPICredito + F.IcmsST) AS ValorTotal, " + Chr(13)
    SQL = SQL + "        SUM(F.Icmsbase + F.Icmsoutras + F.Icmsisento) AS ValorContabil," + Chr(13)
    SQL = SQL + "        M.Nome" + Chr(13)
    SQL = SQL + " FROM EstGems        E," + Chr(13)
    SQL = SQL + "      EstgemsFiscais F," + Chr(13)
    SQL = SQL + "      CadMunicipio   M," + Chr(13)
    SQL = SQL + "      Cadfornecedor  C " + Chr(13)
    SQL = SQL + " WHERE E.Data BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + "   AND E.Empresa = " + MSqlStr(Left(ListaEmpresaSelecionado.List(0), 2)) + Chr(13)
    SQL = SQL + "   AND E.DocumentoEmitente = C.Codigo" + Chr(13)
    SQL = SQL + "   AND E.Registro = F.Registro" + Chr(13)
    SQL = SQL + "   AND C.Codmunicipio = REPLACE(M.Codigo, '-', '')" + Chr(13)
    SQL = SQL + "   AND SUBSTR(F.Cfop, 1, 1) = '1'" + Chr(13)
    SQL = SQL + "   AND E.ProprioTerceiros = 'P'" + Chr(13)
    SQL = SQL + "   AND SUBSTR(E.RegFiscal, 2, 1) = 'U'" + Chr(13)
    SQL = SQL + " GROUP BY E.Empresa, M.Nome" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = "LivDipamB.Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivDipamB.rpt") Then Sql_LivDipamB
    '****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivDipamBTot.rpt") Then
       '*************************************************************************************************************************
       RptSub = "LivDipamBTot.rpt"
       Imprimir.SubreportToChange = RptSub
       If UCase(RptSub) = UCase("LivDipamBTot.rpt") Then Sql_LivDipamB_LivDipamBTot
       Imprimir.SQLQuery = SQL
       Imprimir.SubreportToChange = ""
       '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    Me.Caption = Titulo
    '*****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivDipamB()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     LivRelDipAmb.Empresa," + Chr(13)
    SQL = SQL + "     LivRelDipAmb.Documento," + Chr(13)
    SQL = SQL + "     LivRelDipAmb.Data," + Chr(13)
    SQL = SQL + "     LivRelDipAmb.ValorTotal," + Chr(13)
    SQL = SQL + "     LivRelDipAmb.ValorContabil," + Chr(13)
    SQL = SQL + "     LivRelDipAmb.Codigo," + Chr(13)
    SQL = SQL + "     LivRelDipAmb.Fornecedor," + Chr(13)
    SQL = SQL + "     LivRelDipAmb.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivRelDipAmb LivRelDipAmb," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE WorkEmpRel.Empresa = LivRelDipAmb.Empresa" + Chr(13)
    SQL = SQL + " AND   WorkEmpRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivRelDipAmb.Documento ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivDipamB_LivDipamBTot()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     LivRelDipAmbTot.Empresa," + Chr(13)
    SQL = SQL + "     LivRelDipAmbTot.ValorTotal," + Chr(13)
    SQL = SQL + "     LivRelDipAmbTot.ValorContabil," + Chr(13)
    SQL = SQL + "     LivRelDipAmbTot.Nome" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivRelDipAmbTot LivRelDipAmbTot" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivRelDipAmbTot.Nome ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub


