VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivGiaRJ 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Guia de Informação e Apuração de ICMS - RJ"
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
   Icon            =   "FrmLivGiaRJ.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   30
      TabIndex        =   1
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
      Begin VB.CommandButton CmdBusCam 
         Caption         =   "..."
         Height          =   255
         Left            =   8640
         TabIndex        =   30
         Top             =   5790
         Width           =   385
      End
      Begin VB.TextBox TxtCaminho 
         Height          =   315
         Left            =   3890
         TabIndex        =   27
         Top             =   5790
         Width           =   4650
      End
      Begin VB.Frame Frame3 
         Height          =   5000
         Left            =   4080
         TabIndex        =   20
         Top             =   200
         Width           =   7035
         Begin VB.CommandButton CmdTodosEmpresa 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   3120
            Picture         =   "FrmLivGiaRJ.frx":030A
            Style           =   1  'Graphical
            TabIndex        =   24
            Top             =   3075
            Width           =   350
         End
         Begin VB.CommandButton CmdNenhumEmpresa 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   3480
            Picture         =   "FrmLivGiaRJ.frx":04D4
            Style           =   1  'Graphical
            TabIndex        =   23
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
            TabIndex        =   22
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
            TabIndex        =   21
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
            TabIndex        =   26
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
            TabIndex        =   25
            Top             =   210
            Width           =   6000
         End
      End
      Begin VB.Frame Frame2 
         Height          =   5000
         Left            =   600
         TabIndex        =   2
         Top             =   210
         Width           =   3375
         Begin VB.Frame Frame5 
            Height          =   3435
            Left            =   90
            TabIndex        =   3
            Top             =   1440
            Width           =   3195
            Begin VB.TextBox TxtSequencia 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1300
               MaxLength       =   15
               TabIndex        =   15
               Top             =   2900
               Width           =   1500
            End
            Begin VB.CheckBox ChkSef 
               Caption         =   "Indicador de Gerador da Sef"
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
               TabIndex        =   0
               Top             =   1440
               Value           =   1  'Checked
               Width           =   3000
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
               TabIndex        =   29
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
               TabIndex        =   7
               Top             =   960
               Width           =   3000
            End
            Begin VB.TextBox TxtPreEstimativa 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1300
               TabIndex        =   13
               Top             =   2580
               Width           =   1500
            End
            Begin VB.TextBox TxtSdoCredorST 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1300
               TabIndex        =   11
               Top             =   2280
               Width           =   1500
            End
            Begin VB.TextBox TxtSdoCredor 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1300
               TabIndex        =   9
               Top             =   1980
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
               TabIndex        =   6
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
               TabIndex        =   5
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
               TabIndex        =   4
               Top             =   180
               Width           =   3000
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               Caption         =   "Sequência :"
               Height          =   210
               Left            =   75
               TabIndex        =   14
               Top             =   2955
               Width           =   855
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               Caption         =   "Pré Estimativa :"
               Height          =   210
               Left            =   75
               TabIndex        =   12
               Top             =   2640
               Width           =   1095
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               Caption         =   "Saldo Credor ST:"
               Height          =   210
               Left            =   75
               TabIndex        =   10
               Top             =   2340
               Width           =   1230
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "Saldo Credor :"
               Height          =   210
               Left            =   75
               TabIndex        =   8
               Top             =   2040
               Width           =   1035
            End
         End
         Begin VB.Image Image1 
            Height          =   1230
            Left            =   75
            Picture         =   "FrmLivGiaRJ.frx":069E
            Stretch         =   -1  'True
            Top             =   180
            Width           =   3210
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
         Left            =   9150
         TabIndex        =   19
         ToolTipText     =   "Sair"
         Top             =   5650
         Width           =   1995
         _Version        =   65536
         _ExtentX        =   3528
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivGiaRJ.frx":2D7F
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   600
         Left            =   870
         TabIndex        =   17
         ToolTipText     =   "Gerar Arquivo "
         Top             =   5655
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivGiaRJ.frx":3099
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
         Picture         =   "FrmLivGiaRJ.frx":33B3
         FillStyle       =   1
         CaptionStyle    =   1
      End
      Begin Threed.SSCommand CmdFiltrar 
         Height          =   600
         Left            =   420
         TabIndex        =   16
         ToolTipText     =   "Filtrar Dados"
         Top             =   5655
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivGiaRJ.frx":33CF
      End
      Begin Threed.SSCommand CmdValidar 
         Height          =   600
         Left            =   1350
         TabIndex        =   18
         ToolTipText     =   "Validar"
         Top             =   5640
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivGiaRJ.frx":3969
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Camiho do Arquivo :"
         Height          =   210
         Left            =   2400
         TabIndex        =   28
         Top             =   5820
         Width           =   1455
      End
   End
End
Attribute VB_Name = "FrmLivGiaRJ"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DatMinSql As String
Dim DatMaxSql As String
Dim DatProxSql As String
Dim TabelaDestinatario As String
Dim Linha As Integer
Dim ValorTotal As Double, ArqGia As String
Private Reg30%
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6780
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Termometro.Visible = False
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara
    DatMinSql = MascRetSql
    '****************************************************************************************************************************
    CaminhoGeraTxt = ""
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
    SQL = "SELECT * FROM CadEmpresa  WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + Left(TblCons("Fantasia") + Space(20), 20) + TblCons("Nome"))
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
    CmdImpCancel.Width = 2000
    CmdImpCancel.Left = 9150
    CmdImpCancel.Top = 5650
    '****************************************************************************************************************************
    CmdFiltrar.Visible = True
    CmdImpOk.Visible = False
    CmdValidar.Visible = False
    '****************************************************************************************************************************
    Arq = TxtCaminho + "GIACAM.TXT"
    If ArquivExiste(Arq) Then
        Open Arq For Input As #1
        Line Input #1, WW
        TxtCaminho = WW
    Else
        TxtCaminho = TxtCaminho + "C:\LINNER\"
    End If
    Close #1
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
    Linha = 0
    ValorTotal = 0
    SQL = "SELECT * FROM ContContador WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblContador = AbreTabela.SqlSELECT(SQL)
    Dim Cnpj As String
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    CmdImpOk.Enabled = False
    '****************************************************************************************************************************
    Dim UF(53) As String
    UF(0) = "XX"
    UF(12) = "AC"
    UF(27) = "AL"
    UF(16) = "AP"
    UF(13) = "AM"
    UF(29) = "BA"
    UF(23) = "CE"
    UF(53) = "DF"
    UF(32) = "ES"
    UF(52) = "GO"
    UF(21) = "MA"
    UF(51) = "MT"
    UF(50) = "MS"
    UF(31) = "MG"
    UF(41) = "PA"
    UF(25) = "PB"
    UF(41) = "PR"
    UF(26) = "PE"
    UF(22) = "PI"
    UF(33) = "RJ"
    UF(24) = "RN"
    UF(43) = "RS"
    UF(11) = "RO"
    UF(14) = "RR"
    UF(42) = "SC"
    UF(35) = "SP"
    UF(28) = "SE"
    UF(17) = "TO"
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
    InscEstadual = Right$("00000000" + Cpo, 8)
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
    ArqGia = TxtCaminho + Format(Date, "yyyymmdd") + Format(Time, "hhmmss") + ".GIA"
    Open ArqGia For Output As #1
    SefOK = "S"
    SefTxt = "0.3.3.1   "
    If Me.ChkSef.Value = 0 Then SefOK = "N"  ': SefTxt = "          "
    '****************************************************************************************************************************
    '********************************************* REGISTRO HEADER **************************************************************
    '****************************************************************************************************************************
    Print #1, "0000";                                                   '001/004-Identificador de Registro
    Print #1, Format(Date, "YYYYMMDD");                                 '005/012-Data Geracao
    Print #1, Left(Time, 2); Mid(Time, 4, 2); Mid(Time, 7, 2);          '013/018-Hora
    Print #1, SefOK;                                                    '019/019-Indicador de Gerador da Sef
    Print #1, SefTxt;                                                   '020/029-Texto Versão Sef
    Print #1, Space(816);                                               '030/845-Brancos (Filler)
    Linha = Linha + 1
    MascTip = "#####": MascCpo = Linha: Mascara
    Print #1, MascRet                                                   '846/850-Contador de Linha
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0110 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "0110";                                                   '001/004-Identificador de Registro
    MascTip = "###############": MascCpo = TxtSequencia: Mascara
    Print #1, MascRet;                                                  '005/019-ID_Declaração
    Print #1, InscEstadual;                                             '020/027
    Print #1, Format(TblWorkEmp("Data"), "YYYY");                       '028/031-Referencia Ano
    Print #1, Format(TblWorkEmp("Data"), "MM");                         '032/033-Referencia Mês
    Print #1, "N";                                                      '034/034-Indicador de Retificadora
    Print #1, "M";                                                      '035/035-Indicador de Periodicidade
    Print #1, MLeftSt(TblContador("NomeDiretor"), 64);                  '036/099-Nome Representante Legal
    Print #1, "00"; Left(TblContador("Fone"), 2);                       '100/103-DDD Representante
    Print #1, Mid(TblContador("Fone"), 3, 8);                           '104/111-Fone Representante
    Print #1, MLeftSt(TblContador("Contabilista"), 64);                 '112/175-Nome Contabilista
    Print #1, MLeftSt(TblContador("Email"), 40);                        '176/215-Email Contabilista
    Print #1, "00"; Left(TblContador("Fone"), 2);                       '216/219-DDD Contabilista
    Print #1, Mid(TblContador("Fone"), 3, 8);                           '220/227-Fone Contabilista
    MascTip = "###############": MascCpo = Int(MVal(TxtSdoCredor) * 100 + 0.5): Mascara
    Print #1, MascRet;                                                  '228/242-Saldo Credor
    ValorTotal = ValorTotal + MVal(TxtSdoCredor)
    MascTip = "###############": MascCpo = Int(MVal(TxtSdoCredorST) * 100 + 0.5): Mascara
    Print #1, MascRet;                                                  '243/257-Saldo Credor ST
    ValorTotal = ValorTotal + MVal(TxtSdoCredorST)
    Print #1, Space(255);                                               '258/512-Observação
    Print #1, Space(255);                                               '513/767-Observação ST
    MascTip = "###############": MascCpo = "0": Mascara
    Print #1, MascRet;                                                  '768/782-Saldo Anterior SCE
    MascTip = "###############": MascCpo = "0": Mascara
    Print #1, MascRet;                                                  '783/797-Saldo Credito Energia SCE
    MascTip = "###############": MascCpo = "0": Mascara
    Print #1, MascRet;                                                  '798/812-Valor Estorno Provisao SCE
    MascTip = "###############": MascCpo = "0": Mascara
    Print #1, MascRet;                                                  '813/827-Saldo Provisao SCE
    Print #1, "N";                                                      '828/828-Ind Sem Mov Operacoes Propria
    Print #1, "S";                                                      '829/829-Ind Sem Mov Operacoes Subs Tributaria
    Print #1, "S";                                                      '830/830-Ind Sem Mov Outros Icms
    Print #1, "S";                                                      '831/831-Ind Sem Mov ALC/ZFM
    Print #1, Space(14);                                                '832/845-Brancos (Filler)
    Linha = Linha + 1
    MascTip = "#####": MascCpo = Linha: Mascara
    Print #1, MascRet                                                   '846/850-Contador de Linha
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0120 ****************************************************************
    '****************************************************************************************************************************
    Set TblCons = Nothing
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " Sum(Round(ValorContabil)) AS ValorContabil," + Chr(13)
    SQL = SQL + " Sum(Round(BaseCalculoIcms)) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " Sum(Round(ImpostoIcms)) AS ImpostoIcms," + Chr(13)
    SQL = SQL + " Sum(Round(IsentasIcms)) AS IsentasIcms," + Chr(13)
    SQL = SQL + " Sum(Round(OutrasIcms)) AS OutrasIcms," + Chr(13)
    'SQL = SQL + " Sum(Round(IcmsSt)) AS IcmsSt " + Chr(13)
    SQL = SQL + " CASE WHEN SUBSTR(Cfop,1,1)='2' OR SUBSTR(Cfop,1,1)='6' THEN" + Chr(13)
    SQL = SQL + "                 0" + Chr(13)
    SQL = SQL + "            ELSE " + Chr(13)
    SQL = SQL + "                 Sum(Round(IcmsSt))" + Chr(13)
    SQL = SQL + "            END" + Chr(13)
    SQL = SQL + "           AS  IcmsSt" + Chr(13)
    SQL = SQL + " FROM "
    SQL = SQL + "T" + UsuarioCodigo + "_LivEntradaGia "
    SQL = SQL + " GROUP BY Cfop"
    SQL = SQL + " ORDER BY Cfop"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        While Not (TblCons.EOF)
            Print #1, "0120";                                                   '001/004-Identificador de Registro
            MascTip = "###############": MascCpo = TxtSequencia: Mascara
            Print #1, MascRet;                                                  '005/019-ID_Declaração
            Print #1, TblCons("Cfop");                                          '020/023-Codigo CFOP
            MascTip = "###############": MascCpo = Int(TblCons("ValorContabil") * 100 + 0.5): Mascara
            Print #1, MascRet;                                                  '024/038-ValorContabil
            ValorTotal = ValorTotal + TblCons("ValorContabil")
            MascTip = "###############": MascCpo = Int(TblCons("BaseCalculoIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                                  '039/053-BaseCalculoIcms
            ValorTotal = ValorTotal + TblCons("BaseCalculoIcms")
            MascTip = "###############": MascCpo = Int(TblCons("ImpostoIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                                  '054/068-ImpostoIcms
            ValorTotal = ValorTotal + TblCons("ImpostoIcms")
            MascTip = "###############": MascCpo = Int(TblCons("IsentasIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                                  '069/083-IsentasIcms
            ValorTotal = ValorTotal + TblCons("IsentasIcms")
            MascTip = "###############": MascCpo = Int(TblCons("OutrasIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                                  '084/098-OutrasIcms
            ValorTotal = ValorTotal + TblCons("OutrasIcms")
            MascTip = "###############": MascCpo = "0": Mascara
            Print #1, MascRet;                                                  '099/113-ValorSTributaria
            MascTip = "###############": MascCpo = "0": Mascara
            Print #1, MascRet;                                                  '114/128-ValorImpostoRetido
            Print #1, Space(717);                                               '129/845-Brancos (Filler)
            Linha = Linha + 1
            MascTip = "#####": MascCpo = Linha: Mascara
            Print #1, MascRet                                                   '846/850-Contador de Linha
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0130 ****************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " Sum(Round(ValorContabil)) AS ValorContabil," + Chr(13)
    SQL = SQL + " Sum(Round(BaseCalculoIcms)) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " Sum(Round(ImpostoIcms)) AS ImpostoIcms," + Chr(13)
    SQL = SQL + " Sum(Round(IsentasIcms)) AS IsentasIcms," + Chr(13)
    SQL = SQL + " Sum(Round(OutrasIcms)) AS OutrasIcms," + Chr(13)
    SQL = SQL + " CASE WHEN SUBSTR(Cfop,1,1)='2' OR SUBSTR(Cfop,1,1)='6' THEN" + Chr(13)
    SQL = SQL + "                 0" + Chr(13)
    SQL = SQL + "            ELSE " + Chr(13)
    SQL = SQL + "                 Sum(Round(IcmsSt))" + Chr(13)
    SQL = SQL + "            END" + Chr(13)
    SQL = SQL + "           AS  IcmsSt," + Chr(13)
    SQL = SQL + " Sum(Round(ImpostoIpi)) AS ImpostoIpi" + Chr(13)
    SQL = SQL + " FROM "
    SQL = SQL + "T" + UsuarioCodigo + "_LivSaidaGia "
    SQL = SQL + " GROUP BY Cfop"
    SQL = SQL + " ORDER BY Cfop"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        While Not (TblCons.EOF)
            Print #1, "0130";                                                   '001/004-Identificador de Registro
            MascTip = "###############": MascCpo = TxtSequencia: Mascara
            Print #1, MascRet;                                                  '005/019-ID_Declaração
            Print #1, TblCons("Cfop");                                          '020/023-Codigo CFOP
            MascTip = "###############": MascCpo = Int(TblCons("ValorContabil") * 100 + 0.5): Mascara
            Print #1, MascRet;                                                  '024/038-ValorContabil
            ValorTotal = ValorTotal + TblCons("ValorContabil")
            MascTip = "###############": MascCpo = Int(TblCons("BaseCalculoIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                                  '039/053-BaseCalculoIcms
            ValorTotal = ValorTotal + TblCons("BaseCalculoIcms")
            MascTip = "###############": MascCpo = Int(TblCons("ImpostoIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                                  '054/068-ImpostoIcms
            ValorTotal = ValorTotal + TblCons("ImpostoIcms")
            MascTip = "###############": MascCpo = Int(TblCons("IsentasIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                                  '069/083-IsentasIcms
            ValorTotal = ValorTotal + TblCons("IsentasIcms")
            MascTip = "###############": MascCpo = Int(TblCons("OutrasIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                                  '084/098-OutrasIcms
            ValorTotal = ValorTotal + TblCons("OutrasIcms")
            MascTip = "###############": MascCpo = "0": Mascara
            Print #1, MascRet;                                                  '099/113-ValorSTributaria
            MascTip = "###############": MascCpo = "0": Mascara
            Print #1, MascRet;                                                  '114/128-ValorImpostoRetido
            Print #1, Space(717);                                               '129/845-Brancos (Filler)
            Linha = Linha + 1
            MascTip = "#####": MascCpo = Linha: Mascara
            Print #1, MascRet                                                   '846/850-Contador de Linha
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0140 ****************************************************************
    '****************************************************************************************************************************
    For A = 1 To 6
        SQL = "SELECT " + Chr(13)
        SQL = SQL + "A.CodOutDebitos" + CStr(A) + Chr(13)
        SQL = SQL + ",A.NomeOutDebitos" + CStr(A) + Chr(13)
        SQL = SQL + ",A.OutrosDebitos" + CStr(A) + Chr(13)
        SQL = SQL + "FROM LivSaldoApu A " + Chr(13)
        SQL = SQL + "WHERE EXISTS (SELECT 1 FROM LivOcorResp B " + Chr(13)
        SQL = SQL + "              WHERE B.SubTipo = '02'" + Chr(13)
        SQL = SQL + "              AND (A.CodOutDebitos" + CStr(A) + "= B.Codigo" + Chr(13)
        SQL = SQL + " ))"
        SQL = SQL + "AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
                Print #1, "0140";                                                   '001/004-Identificador de Registro
                MascTip = "###############": MascCpo = TxtSequencia: Mascara
                Print #1, MascRet;                                                  '005/019-ID_Declaração
                MascTip = "#####": MascCpo = TblCons(0): Mascara
                Print #1, MascRet;                                                  '020/024-ID_Declaração
                MascTip = "###############": MascCpo = Int(TblCons(2) * 100 + 0.5): Mascara
                Print #1, MascRet;                                                  '025/039-OutrasIcms
                ValorTotal = ValorTotal + TblCons(2)
                Print #1, MLeftSt(TblCons(2), 150);                                 '040/189-Descrição
                Print #1, Space(120);                                               '190/309-Valor Complementar1
                Print #1, Space(120);                                               '310/429-Valor Complementar2
                Print #1, Space(120);                                               '430/549-Valor Complementar3
                Print #1, Space(120);                                               '550/669-Valor Complementar4
                Print #1, Space(120);                                               '670/789-Valor Complementar5
                Print #1, Space(56);                                                '790/845-Brancos (Filler)
                Linha = Linha + 1
                MascTip = "#####": MascCpo = Linha: Mascara
                Print #1, MascRet                                                   '846/850-Contador de Linha
        End If
        Set TblCons = Nothing
    Next A
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0150 ****************************************************************
    '****************************************************************************************************************************
    For A = 1 To 6
        SQL = "SELECT " + Chr(13)
        SQL = SQL + "A.CodEstCreditos" + CStr(A) + Chr(13)
        SQL = SQL + ",A.NomeEstCreditos" + CStr(A) + Chr(13)
        SQL = SQL + ",A.EstornoCreditos" + CStr(A) + Chr(13)
        SQL = SQL + "FROM LivSaldoApu A " + Chr(13)
        SQL = SQL + "WHERE EXISTS (SELECT 1 FROM LivOcorResp B " + Chr(13)
        SQL = SQL + "              WHERE B.SubTipo = '03'" + Chr(13)
        SQL = SQL + "              AND (A.CodEstCreditos" + CStr(A) + "= B.Codigo" + Chr(13)
        SQL = SQL + " ))"
        SQL = SQL + "AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
                Print #1, "0150";                                                   '001/004-Identificador de Registro
                MascTip = "###############": MascCpo = TxtSequencia: Mascara
                Print #1, MascRet;                                                  '005/019-ID_Declaração
                MascTip = "#####": MascCpo = TblCons(0): Mascara
                Print #1, MascRet;                                                  '020/024-ID_Declaração
                MascTip = "###############": MascCpo = Int(TblCons(2) * 100 + 0.5): Mascara
                Print #1, MascRet;                                                  '025/039-OutrasIcms
                ValorTotal = ValorTotal + TblCons(2)
                Print #1, MLeftSt(TblCons(2), 150);                                 '040/189-Descrição
                Print #1, Space(120);                                               '190/309-Valor Complementar1
                Print #1, Space(120);                                               '310/429-Valor Complementar2
                Print #1, Space(120);                                               '430/549-Valor Complementar3
                Print #1, Space(120);                                               '550/669-Valor Complementar4
                Print #1, Space(120);                                               '670/789-Valor Complementar5
                Print #1, Space(56);                                                '790/845-Brancos (Filler)
                Linha = Linha + 1
                MascTip = "#####": MascCpo = Linha: Mascara
                Print #1, MascRet                                                   '846/850-Contador de Linha
        End If
        Set TblCons = Nothing
    Next A
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0160 ****************************************************************
    '****************************************************************************************************************************
    For A = 1 To 6
        SQL = "SELECT " + Chr(13)
        SQL = SQL + "A.CodOutCreditos" + CStr(A) + Chr(13)
        SQL = SQL + ",A.NomeOutCreditos" + CStr(A) + Chr(13)
        SQL = SQL + ",A.OutrosCreditos" + CStr(A) + Chr(13)
        SQL = SQL + "FROM LivSaldoApu A " + Chr(13)
        SQL = SQL + "WHERE EXISTS (SELECT 1 FROM LivOcorResp B " + Chr(13)
        SQL = SQL + "              WHERE B.SubTipo = '07'" + Chr(13)
        SQL = SQL + "              AND (A.CodOutCreditos" + CStr(A) + "= B.Codigo" + Chr(13)
        SQL = SQL + " ))"
        SQL = SQL + "AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
                Print #1, "0160";                                                   '001/004-Identificador de Registro
                MascTip = "###############": MascCpo = TxtSequencia: Mascara
                Print #1, MascRet;                                                  '005/019-ID_Declaração
                MascTip = "#####": MascCpo = TblCons(0): Mascara
                Print #1, MascRet;                                                  '020/024-ID_Declaração
                MascTip = "###############": MascCpo = Int(TblCons(2) * 100 + 0.5): Mascara
                Print #1, MascRet;                                                  '025/039-OutrasIcms
                ValorTotal = ValorTotal + TblCons(2)
                Print #1, MLeftSt(TblCons(2), 150);                                 '040/189-Descrição
                Print #1, Space(120);                                               '190/309-Valor Complementar1
                Print #1, Space(120);                                               '310/429-Valor Complementar2
                Print #1, Space(120);                                               '430/549-Valor Complementar3
                Print #1, Space(120);                                               '550/669-Valor Complementar4
                Print #1, Space(120);                                               '670/789-Valor Complementar5
                Print #1, Space(56);                                                '790/845-Brancos (Filler)
                Linha = Linha + 1
                MascTip = "#####": MascCpo = Linha: Mascara
                Print #1, MascRet                                                   '846/850-Contador de Linha
        End If
        Set TblCons = Nothing
    Next A
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0170 ****************************************************************
    '****************************************************************************************************************************
    For A = 1 To 6
        SQL = "SELECT " + Chr(13)
        SQL = SQL + "A.CodEstDebitos" + CStr(A) + Chr(13)
        SQL = SQL + ",A.NomeEstDebitos" + CStr(A) + Chr(13)
        SQL = SQL + ",A.EstornoDebitos" + CStr(A) + Chr(13)
        SQL = SQL + "FROM LivSaldoApu A " + Chr(13)
        SQL = SQL + "WHERE EXISTS (SELECT 1 FROM LivOcorResp B " + Chr(13)
        SQL = SQL + "              WHERE B.SubTipo = '08'" + Chr(13)
        SQL = SQL + "              AND (A.CodEstDebitos" + CStr(A) + "= B.Codigo" + Chr(13)
        SQL = SQL + " ))"
        SQL = SQL + "AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
                Print #1, "0170";                                                   '001/004-Identificador de Registro
                MascTip = "###############": MascCpo = TxtSequencia: Mascara
                Print #1, MascRet;                                                  '005/019-ID_Declaração
                MascTip = "#####": MascCpo = TblCons(0): Mascara
                Print #1, MascRet;                                                  '020/024-ID_Declaração
                MascTip = "###############": MascCpo = Int(TblCons(2) * 100 + 0.5): Mascara
                Print #1, MascRet;                                                  '025/039-OutrasIcms
                ValorTotal = ValorTotal + TblCons(2)
                Print #1, MLeftSt(TblCons(2), 150);                                 '040/189-Descrição
                Print #1, Space(120);                                               '190/309-Valor Complementar1
                Print #1, Space(120);                                               '310/429-Valor Complementar2
                Print #1, Space(120);                                               '430/549-Valor Complementar3
                Print #1, Space(120);                                               '550/669-Valor Complementar4
                Print #1, Space(120);                                               '670/789-Valor Complementar5
                Print #1, Space(56);                                                '790/845-Brancos (Filler)
                Linha = Linha + 1
                MascTip = "#####": MascCpo = Linha: Mascara
                Print #1, MascRet                                                   '846/850-Contador de Linha
        End If
        Set TblCons = Nothing
    Next A
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0180 ****************************************************************
    '****************************************************************************************************************************
    For A = 1 To 6
        SQL = "SELECT " + Chr(13)
        SQL = SQL + "A.CodOutDebitos" + CStr(A) + Chr(13)
        SQL = SQL + ",A.NomeOutDebitos" + CStr(A) + Chr(13)
        SQL = SQL + ",A.OutrosDebitos" + CStr(A) + Chr(13)
        SQL = SQL + "FROM LivSaldoApu A " + Chr(13)
        SQL = SQL + "WHERE EXISTS (SELECT 1 FROM LivOcorResp B " + Chr(13)
        SQL = SQL + "              WHERE B.SubTipo = '14'" + Chr(13)
        SQL = SQL + "              AND (A.CodOutDebitos" + CStr(A) + "= B.Codigo" + Chr(13)
        SQL = SQL + " ))"
        SQL = SQL + "AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
                Print #1, "0180";                                                   '001/004-Identificador de Registro
                MascTip = "###############": MascCpo = TxtSequencia: Mascara
                Print #1, MascRet;                                                  '005/019-ID_Declaração
                MascTip = "#####": MascCpo = TblCons(0): Mascara
                Print #1, MascRet;                                                  '020/024-ID_Declaração
                MascTip = "###############": MascCpo = Int(TblCons(2) * 100 + 0.5): Mascara
                Print #1, MascRet;                                                  '025/039-OutrasIcms
                ValorTotal = ValorTotal + TblCons(2)
                Print #1, MLeftSt(TblCons(2), 150);                                 '040/189-Descrição
                Print #1, Space(120);                                               '190/309-Valor Complementar1
                Print #1, Space(120);                                               '310/429-Valor Complementar2
                Print #1, Space(120);                                               '430/549-Valor Complementar3
                Print #1, Space(120);                                               '550/669-Valor Complementar4
                Print #1, Space(120);                                               '670/789-Valor Complementar5
                Print #1, Space(56);                                                '790/845-Brancos (Filler)
                Linha = Linha + 1
                MascTip = "#####": MascCpo = Linha: Mascara
                Print #1, MascRet                                                   '846/850-Contador de Linha
        End If
        Set TblCons = Nothing
    Next A
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0190 ****************************************************************
    '****************************************************************************************************************************
    For A = 1 To 6
        SQL = "SELECT " + Chr(13)
        SQL = SQL + "A.CodDebEsp" + CStr(A) + Chr(13)
        SQL = SQL + ",A.NomeDebEsp" + CStr(A) + Chr(13)
        SQL = SQL + ",A.DebitosEspeciais" + CStr(A) + Chr(13)
        SQL = SQL + "FROM LivSaldoApu A " + Chr(13)
        SQL = SQL + "WHERE EXISTS (SELECT 1 FROM LivOcorResp B " + Chr(13)
        SQL = SQL + "              WHERE B.SubTipo = '30'" + Chr(13)
        SQL = SQL + "              AND (A.CodDebEsp" + CStr(A) + "= B.Codigo" + Chr(13)
        SQL = SQL + " ))"
        SQL = SQL + "AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
                Print #1, "0190";                                                   '001/004-Identificador de Registro
                MascTip = "###############": MascCpo = TxtSequencia: Mascara
                Print #1, MascRet;                                                  '005/019-ID_Declaração
                MascTip = "#####": MascCpo = TblCons(0): Mascara
                Print #1, MascRet;                                                  '020/024-ID_Declaração
                MascTip = "###############": MascCpo = Int(TblCons(2) * 100 + 0.5): Mascara
                Print #1, MascRet;                                                  '025/039-OutrasIcms
                ValorTotal = ValorTotal + TblCons(2)
                Print #1, MLeftSt(TblCons(2), 150);                                 '040/189-Descrição
                Print #1, Space(120);                                               '190/309-Valor Complementar1
                Print #1, Space(120);                                               '310/429-Valor Complementar2
                Print #1, Space(120);                                               '430/549-Valor Complementar3
                Print #1, Space(120);                                               '550/669-Valor Complementar4
                Print #1, Space(120);                                               '670/789-Valor Complementar5
                Print #1, Space(56);                                                '790/845-Brancos (Filler)
                Linha = Linha + 1
                MascTip = "#####": MascCpo = Linha: Mascara
                Print #1, MascRet                                                   '846/850-Contador de Linha
        End If
        Set TblCons = Nothing
    Next A
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0200 ****************************************************************
    '****************************************************************************************************************************
    For A = 1 To 6
        SQL = "SELECT " + Chr(13)
        SQL = SQL + "A.CodOutDebitos" + CStr(A) + Chr(13)
        SQL = SQL + ",A.NomeOutDebitos" + CStr(A) + Chr(13)
        SQL = SQL + ",A.OutrosDebitos" + CStr(A) + Chr(13)
        SQL = SQL + "FROM LivSaldoApu A " + Chr(13)
        SQL = SQL + "WHERE EXISTS (SELECT 1 FROM LivOcorResp B " + Chr(13)
        SQL = SQL + "              WHERE B.SubTipo = '02'" + Chr(13)
        SQL = SQL + "              AND (A.CodOutDebitos" + CStr(A) + "= B.Codigo" + Chr(13)
        SQL = SQL + " ))"
        SQL = SQL + "AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
                Print #1, "0200";                                                   '001/004-Identificador de Registro
                MascTip = "###############": MascCpo = TxtSequencia: Mascara
                Print #1, MascRet;                                                  '005/019-ID_Declaração
                MascTip = "#####": MascCpo = TblCons(0): Mascara
                Print #1, MascRet;                                                  '020/024-ID_Declaração
                MascTip = "###############": MascCpo = Int(TblCons(2) * 100 + 0.5): Mascara
                Print #1, MascRet;                                                  '025/039-OutrasIcms
                ValorTotal = ValorTotal + TblCons(2)
                Print #1, MLeftSt(TblCons(2), 150);                                 '040/189-Descrição
                Print #1, Space(120);                                               '190/309-Valor Complementar1
                Print #1, Space(120);                                               '310/429-Valor Complementar2
                Print #1, Space(120);                                               '430/549-Valor Complementar3
                Print #1, Space(120);                                               '550/669-Valor Complementar4
                Print #1, Space(120);                                               '670/789-Valor Complementar5
                Print #1, Space(56);                                                '790/845-Brancos (Filler)
                Linha = Linha + 1
                MascTip = "#####": MascCpo = Linha: Mascara
                Print #1, MascRet                                                   '846/850-Contador de Linha
        End If
        Set TblCons = Nothing
    Next A
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0210 ****************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " Cfop,UF," + Chr(13)
    SQL = SQL + " Sum(Round(ValorContabilNc)) AS ValorContabilNc," + Chr(13)
    SQL = SQL + " Sum(Round(BaseCalculoIcmsNc)) AS BaseCalculoIcmsNc," + Chr(13)
    SQL = SQL + " Sum(Round(ValorContabil)) AS ValorContabil," + Chr(13)
    SQL = SQL + " Sum(Round(BaseCalculoIcms)) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " Sum(Round(ImpostoIcms)) AS ImpostoIcms," + Chr(13)
    SQL = SQL + " Sum(Round(IsentasIcms)) AS IsentasIcms," + Chr(13)
    SQL = SQL + " Sum(Round(OutrasIcms)) AS OutrasIcms," + Chr(13)
   'SQL = SQL + " Sum(Round(IcmsSt)) AS IcmsSt " + Chr(13)
    SQL = SQL + " CASE WHEN UF <> " + MSqlStr(EmpresaUF) + " THEN" + Chr(13)
    SQL = SQL + "                 0" + Chr(13)
    SQL = SQL + "            ELSE " + Chr(13)
    SQL = SQL + "                 Sum(Round(IcmsSt))" + Chr(13)
    SQL = SQL + "            END" + Chr(13)
    SQL = SQL + "           AS  IcmsSt" + Chr(13)
    SQL = SQL + " FROM "
    SQL = SQL + "T" + UsuarioCodigo + "_LivEntradaGia "
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " LPAD(Cfop,1) IN (" + MSqlStr("2") + "," + MSqlStr("6") + ")"
    SQL = SQL + " GROUP BY Cfop,UF "
    SQL = SQL + " ORDER BY Cfop,UF"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        While Not (TblCons.EOF)
            Print #1, "0210";                                                   '001/004-Identificador de Registro
            MascTip = "###############": MascCpo = TxtSequencia: Mascara
            Print #1, MascRet;                                                  '005/019-ID_Declaração
            For A = 0 To 53
                If UF(A) = TblCons("Uf") Then
                    MascTip = "###": MascCpo = Trim(A): Mascara
                    Print #1, MascRet;                                          '020/022-UF
                    Exit For
                End If
            Next A
            MascTip = "###############": MascCpo = Int(TblCons("ValorContabil") * 100 + 0.5): Mascara
            Print #1, MascRet;                                                  '023/037-ValorContabil
            ValorTotal = ValorTotal + TblCons("ValorContabil")
            MascTip = "###############": MascCpo = Int(TblCons("BaseCalculoIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                                  '038/052-BaseCalculoIcms
            ValorTotal = ValorTotal + TblCons("BaseCalculoIcms")
            MascTip = "###############": MascCpo = Int((TblCons("OutrasIcms") + TblCons("IsentasIcms")) * 100 + 0.5): Mascara
            Print #1, MascRet;                                                  '053/067-OutrasIcms
            ValorTotal = ValorTotal + (TblCons("OutrasIcms") + TblCons("IsentasIcms"))
            MascTip = "###############": MascCpo = "0": Mascara
            Print #1, MascRet;                                                  '068/082-Petroleo/Energia
            MascTip = "###############": MascCpo = "0": Mascara
            Print #1, MascRet;                                                  '083/097-Valor Outros Impostos
            Print #1, Space(748);                                               '098/845-Brancos (Filler)
            Linha = Linha + 1
            MascTip = "#####": MascCpo = Linha: Mascara
            Print #1, MascRet                                                   '846/850-Contador de Linha
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0220 ****************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " Cfop ,UF," + Chr(13)
    SQL = SQL + " Sum(Round(ValorContabilNc)) AS ValorContabilNc," + Chr(13)
    SQL = SQL + " Sum(Round(BaseCalculoIcmsNc)) AS BaseCalculoIcmsNc," + Chr(13)
    SQL = SQL + " Sum(Round(ValorContabil)) AS ValorContabil," + Chr(13)
    SQL = SQL + " Sum(Round(BaseCalculoIcms)) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " Sum(Round(ImpostoIcms)) AS ImpostoIcms," + Chr(13)
    SQL = SQL + " Sum(Round(IsentasIcms)) AS IsentasIcms," + Chr(13)
    SQL = SQL + " Sum(Round(OutrasIcms)) AS OutrasIcms," + Chr(13)
   'SQL = SQL + " Sum(Round(IcmsSt)) AS IcmsSt " + Chr(13)
    SQL = SQL + " CASE WHEN UF <> " + MSqlStr(EmpresaUF) + " THEN" + Chr(13)
    SQL = SQL + "                 0" + Chr(13)
    SQL = SQL + "            ELSE " + Chr(13)
    SQL = SQL + "                 Sum(Round(IcmsSt))" + Chr(13)
    SQL = SQL + "            END" + Chr(13)
    SQL = SQL + "           AS  IcmsSt" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "T" + UsuarioCodigo + "_LivSaidaGia " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " LPAD(Cfop,1) IN (" + MSqlStr("2") + "," + MSqlStr("6") + ")"
    SQL = SQL + " GROUP BY Cfop,UF "
    SQL = SQL + " ORDER BY Cfop,UF "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        While Not (TblCons.EOF)
            Print #1, "0220";                                                   '001/004-Identificador de Registro
            MascTip = "###############": MascCpo = TxtSequencia: Mascara
            Print #1, MascRet;                                                  '005/019-ID_Declaração
            For A = 0 To 53
                If UF(A) = TblCons("Uf") Then
                    MascTip = "###": MascCpo = A: Mascara
                    Print #1, MascRet;                                          '020/022-UF
                    Exit For
                End If
            Next A
            MascTip = "###############": MascCpo = Int(TblCons("ValorContabilNc") * 100 + 0.5): Mascara
            Print #1, MascRet;                                                  '023/037-ValorContabilNc
            ValorTotal = ValorTotal + TblCons("ValorContabilNc")
            If TblCons("ValorContabilNc") = 0 Then
                MascTip = "###############": MascCpo = Int(TblCons("ValorContabil") * 100 + 0.5): Mascara
            Else
                MascTip = "###############": MascCpo = "0": Mascara
            End If
            ValorTotal = ValorTotal + TblCons("ValorContabil")
            Print #1, MascRet;                                                  '038/052-ValorContabil
            MascTip = "###############": MascCpo = Int(TblCons("BaseCalculoIcmsNc") * 100 + 0.5): Mascara
            Print #1, MascRet;                                                  '053/067-BaseCalculoIcmsNc
            ValorTotal = ValorTotal + TblCons("BaseCalculoIcmsNc")
            If TblCons("ValorContabilNc") = 0 Then
                MascTip = "###############": MascCpo = Int(TblCons("BaseCalculoIcms") * 100 + 0.5): Mascara
            Else
                MascTip = "###############": MascCpo = "0": Mascara
            End If
            Print #1, MascRet;                                                  '068/082-BaseCalculoIcms
            ValorTotal = ValorTotal + TblCons("BaseCalculoIcms")
            NOutras = TblCons("IsentasIcms") + TblCons("OutrasIcms")
            'MascTip = "###############": MascCpo = Int(TblCons("OutrasIcms") * 100 + 0.5): Mascara
            MascTip = "###############": MascCpo = Int(NOutras * 100 + 0.5): Mascara
            Print #1, MascRet;                                                  '083/097-OutrasIcms
            ValorTotal = ValorTotal + TblCons("OutrasIcms") + TblCons("IsentasIcms")
            MascTip = "###############": MascCpo = Int(TblCons("IcmsSt") * 100 + 0.5): Mascara
            Print #1, MascRet;                                                  '098/112-ValorSTributaria
            ValorTotal = ValorTotal + TblCons("IcmsSt")
            Print #1, Space(733);                                               '113/845-Brancos (Filler)
            Linha = Linha + 1
            MascTip = "#####": MascCpo = Linha: Mascara
            Print #1, MascRet                                                   '846/850-Contador de Linha
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO TRAILLER ************************************************************
    '****************************************************************************************************************************
    Print #1, "9999";                                                   '001/004-Identificador de Registro
    'MascTip = "#########################": MascCpo = Int(ValorTotal * 100 + 0.5): Mascara
    MascTip = "#########################": MascCpo = Int(ValorTotal * 100): Mascara
    Print #1, MascRet;                                                  '005/029-Somatorio de Valores Monetarios
    Print #1, "00001";                                                  '030/034-Total de Declarações
    Linha = Linha + 1
    MascTip = "#####": MascCpo = Linha: Mascara
    Print #1, MascRet;                                                  '846/850-Contador de Linha
    Print #1, Space(806);                                               '040/845-Brancos (Filler)
    MascTip = "#####": MascCpo = Linha: Mascara
    Print #1, MascRet                                                   '846/850-Contador de Linha
    '****************************************************************************************************************************
1000
    Close #1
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
    SQL = SQL + " ORDER BY VendaPedido.DataPedido, VendaPedido.Registro " + Chr(13)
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
    SQL = SQL + " VendaPedidoFiscais.IcmsBase + VendaPedidoFiscais.IcmsIsento + VendaPedidoFiscais.IcmsOutras  + VendaPedidoFiscais.IpiCredito AS Contabil " + " ," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IcmsBase," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.Aliquota," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IcmsIsento," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IcmsOutras," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IcmsSt," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IpiBase," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IpiCredito," + Chr(13)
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
                    Imposto = MVal(TblConsVendaPedido("IcmsBase")) * MVal(TblConsVendaPedido("Aliquota")) / 100
                End If
                Imposto = Int(Imposto * 100 + 0.5) / 100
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
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Registro IN (SELECT Registro FROM VendaEcfFiscais)"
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
                            Imposto = MVal(TblConsVendaEcfFiscais("IcmsBase")) * MVal(TblConsVendaEcfFiscais("Aliquota")) / 100
                            Imposto = Int(Imposto * 100 + 0.5) / 100
                            SQL = SQL + MSqlNum(Imposto) + ", " + Chr(13)                                       'ImpostoIcms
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
    If ChkIndustria.Value = 1 Then
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SUBSTR(EstGemsFiscais.Cfop,2,3) NOT IN (" + MSqlStr("602") + "," + MSqlStr("949") + "," + MSqlStr("352") + ")"
    End If
    SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = TblCons(0) + 1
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
    SQL = SQL + "     EstGemsFiscais.Aliquota ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsBase+EstGemsFiscais.IcmsIsento+EstGemsFiscais.IcmsOutras+EstGemsFiscais.IcmsSt+EstGemsFiscais.IpiCredito AS Contabil," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsBase," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsSt," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsIsento ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsOutras ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiBase ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiIsento ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiOutras ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiCredito ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.TipoMovimento ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.Decreto ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.Cfop" + Chr(13)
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
    If ChkIndustria.Value = 1 Then
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SUBSTR(EstGemsFiscais.Cfop,2,3) NOT IN (" + MSqlStr("602") + "," + MSqlStr("949") + "," + MSqlStr("352") + ")"
    End If
    SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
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
            SQL = SQL + MSqlStr(TblConsEstgems("Documento")) + ", " + Chr(13)                     'Numeracao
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
            Imposto = MVal(TblConsEstgems("IcmsBase")) * MVal(TblConsEstgems("Aliquota")) / 100
            Imposto = Int(Imposto * 100 + 0.5) / 100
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
            SQL = SQL + MSqlNum(TblConsEstgems("IpiCredito")) + ", " + Chr(13)                    'ImpostoIpi
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'IsentasIpi
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'OutrasIpi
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
    CmdValidar.Enabled = False
    '****************************************************************************************************************************
    Set Chamada = CreateObject("Wscript.Shell")
    Chamada.Run "NotePad " + ArqGia, 1, 0
    Set Chamada = Nothing
    '****************************************************************************************************************************
    CmdValidar.Enabled = True
    '****************************************************************************************************************************
    Unload Me
    '****************************************************************************************************************************
    'Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    'Dim Linha As String
    'ArqTxt = "C:\Linner\GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".TXT"
    'ArqTmp = "C:\Linner\GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".TMP"
    ''ArqTem = "C:\Linner\GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".TEM"
    'ArqPrf = TxtCaminho + "GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".PRF"
    'ArqMor = TxtCaminho + "GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".P" + TblWorkEmp("Empresa")
    'If ArquivExiste(ArqPrf) Then Kill ArqPrf
    'Set Chamada = CreateObject("Wscript.Shell")
    'Sort = "F:\UTIL\SORTCOM I 1000 CR-DELIM ; S " + ArqTxt + ";O " + ArqTmp + " ;K 1,27 DES;P0;G"
    'Chamada.Run Sort, 0, 1
    'Set Chamada = Nothing
    'Open ArqTmp For Input As #1
    'Open ArqTem For Output As #2
    'Reg05% = 0: Reg10% = 0: Reg14% = 0: Reg18% = 0: Reg20% = 0: Reg25% = 0:  Reg31% = 0
    'While Not (EOF(1))
    '    Line Input #1, Linha
    '    If Mid$(Linha, 22, 2) = "01" And EntraOk% = 0 Then
    '        Linha = Left$(Linha, InStr(Linha, "????") - 1)
    '        Linha = Linha + Right$("0000" + Mid$(Str$(Reg05%), 2, 4), 4)
    '        Reg05% = 0
    '        Reg10% = 0
    '        Reg14% = 0
    '        Reg18% = 0
    '        Reg20% = 0
    '        Reg25% = 0
    '        Reg31% = 0
    '        EntraOk% = 1
    '        Print #2, Linha
    '        GoTo 10000
    '    End If
    '    If Mid$(Linha, 22, 2) = "05" Then
    '        Reg05% = Reg05% + 1
     '       Linha = Left$(Linha, InStr(Linha, "????") - 1)
     ''       Linha = Linha + Right$("0000" + Mid$(Str$(Reg10%), 2, 4), 4)
     '       Linha = Linha + Right$("0000" + Mid$(Str$(Reg20%), 2, 4), 4)
     '       Linha = Linha + Right$("0000" + Mid$(Str$(Reg30%), 2, 4), 4)
     '       Linha = Linha + Right$("0000" + Mid$(Str$(Reg31%), 2, 4), 4)
     '       Reg10% = 0
      '      Reg14% = 0
      '      Reg18% = 0
      '      Reg20% = 0
   '         Reg25% = 0
   '         Reg30% = 0
   '         Reg31% = 0
    '    End If
    ''    If Mid$(Linha, 22, 2) = "10" Then
    '        Reg10% = Reg10% + 1
    '        Linha = Left(Linha, InStr(Linha, "????") - 1) + Right("0000" + Mid(Str(Reg14%), 2, 4), 4)
    '        Reg14% = 0
    '        Reg18% = 0
     '       Reg20% = 0
     '       Reg25% = 0
     '   End If
     '   If Mid$(Linha, 22, 2) = "14" Then
     '       Reg14% = Reg14% + 1
     '       If Reg18% <> 0 Then
     '           Linha = Left$(Linha, InStr(Linha, "@") - 1) + "1" + Right$("0000" + Mid$(Str$(Reg18%), 2, 4), 4)
      '      Else
      '          Linha = Left$(Linha, InStr(Linha, "@") - 1) + "0" + Right$("0000" + Mid$(Str$(Reg18%), 2, 4), 4)
      ''      End If
      '      Reg18% = 0
 '           Reg20% = 0
 '           Reg25% = 0
  '      End If
 '       If Mid$(Linha, 22, 2) = "18" Then Reg18% = Reg18% + 1
  '      If Mid$(Linha, 22, 2) = "20" Then
  '          Reg20% = Reg20% + 1
  ''          Linha = Left$(Linha, InStr(Linha, "????") - 1) + Right$("0000" + Mid$(Str$(Reg25%), 2, 4), 4)
  '          Reg25% = 0
  '      End If
  '      If Mid$(Linha, 22, 2) = "25" Then Reg25% = Reg25% + 1
  '      If Mid$(Linha, 22, 2) = "31" Then Reg31% = Reg31% + 1
  '      Print #2, Linha
  '  Wend
10000
   ' Close
    '****************************************************************************************************************************
   ' Screen.MousePointer = 0
    '****************************************************************************************************************************
   ' Set Chamada = CreateObject("Wscript.Shell")
    'Sort = "F:\UTIL\SORTCOM I 1000 CR-DELIM ; S " + ArqTem + ";O " + ArqTmp + " ;K 1,27;P0;G"
   ' Sort = "F:\UTIL\SORTCOM I 1000 CR-DELIM ; S " + ArqTem + ";O " + ArqTmp + " ;K 22,23;P0;G"
   ' Chamada.Run Sort, 0, 1
   ' Set Chamada = Nothing
   ' Open ArqPrf For Output As #2
   ' Open ArqTmp For Input As #1
    'While Not (EOF(1))
  '      Line Input #1, Linha
  '      Print #2, Mid$(Linha, 22)
  '  Wend
  '  Close
   ' Set Chamada = CreateObject("Wscript.Shell")
   ' Chamada.Run "NotePad " + ArqPrf, 1, 0
   ' Set Chamada = Nothing
    'If ArquivExiste(ArqMor) Then Kill ArqMor
   ' FileCopy ArqPrf, ArqMor
    ''Kill ArqTmp
    'Kill ArqTem
    '****************************************************************************************************************************
    'CmdFiltrar.Visible = True
    'CmdImpOk.Visible = False
    'CmdValidar.Visible = False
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
Private Sub TxtSequencia_GotFocus()
    TxtSequencia.SelStart = 0
    TxtSequencia.SelLength = Len(TxtSequencia)
    TxtSequencia.BackColor = &H80000016
End Sub
Private Sub TxtSequencia_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSequencia_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSequencia_LostFocus()
    TxtSequencia.BackColor = &H80000005
    If Len(TxtSequencia) <> 0 Then
        MascTip = "###############": MascCpo = TxtSequencia: Mascara: TxtSequencia = MascRet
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
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
Private Sub CmdBusCam_Click()
    FocoPoint = True
    Set Foco = Me.TxtCaminho
    FrmCaminho.Show
End Sub
