VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivRelEcfMapa 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatórios Mapa Mensal  de Registradoras-Ecfs e Sats"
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
   Icon            =   "FrmLivRelEcfMapa.frx":0000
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
      Begin VB.Frame Frame2 
         Height          =   5000
         Left            =   450
         TabIndex        =   1
         Top             =   180
         Width           =   5325
         Begin VB.CheckBox ChkCancelado 
            Alignment       =   1  'Right Justify
            Caption         =   "e  Analisa Cancelados"
            ForeColor       =   &H000000FF&
            Height          =   210
            Left            =   3200
            TabIndex        =   9
            Top             =   2200
            Value           =   1  'Checked
            Width           =   1950
         End
         Begin VB.OptionButton OptRel 
            Caption         =   "Mapa Resumo Mensal-Todas Ecfs"
            Height          =   210
            Index           =   6
            Left            =   300
            TabIndex        =   4
            Top             =   1000
            Width           =   3345
         End
         Begin VB.OptionButton OptRel 
            Caption         =   "Mapa Resumo Diario"
            Height          =   210
            Index           =   5
            Left            =   300
            TabIndex        =   2
            Top             =   400
            Width           =   3345
         End
         Begin VB.OptionButton OptRel 
            Caption         =   "Confronta a Capa da ECF com Itens"
            ForeColor       =   &H000000FF&
            Height          =   210
            Index           =   4
            Left            =   300
            TabIndex        =   8
            Top             =   2200
            Width           =   3345
         End
         Begin VB.CheckBox ChkDesconto 
            Caption         =   "Diminuir desconto do Saldo GT"
            Height          =   375
            Left            =   1000
            TabIndex        =   10
            Top             =   3600
            Value           =   1  'Checked
            Width           =   2535
         End
         Begin VB.OptionButton OptRel 
            Caption         =   "Relatório de Conferência"
            Height          =   210
            Index           =   3
            Left            =   300
            TabIndex        =   7
            Top             =   1900
            Visible         =   0   'False
            Width           =   3345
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
            Left            =   2730
            MaxLength       =   10
            TabIndex        =   12
            Top             =   4290
            Width           =   1200
         End
         Begin VB.OptionButton OptRel 
            Caption         =   "Resumo das ECFS "
            Height          =   210
            Index           =   2
            Left            =   300
            TabIndex        =   6
            Top             =   1600
            Width           =   3345
         End
         Begin VB.OptionButton OptRel 
            Caption         =   "Livros Mapa Resumo Mensal "
            Height          =   210
            Index           =   1
            Left            =   300
            TabIndex        =   5
            Top             =   1300
            Width           =   3345
         End
         Begin VB.OptionButton OptRel 
            Caption         =   "Mapa Resumo Mensal"
            Height          =   210
            Index           =   0
            Left            =   300
            TabIndex        =   3
            Top             =   700
            Value           =   -1  'True
            Width           =   3345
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
            Left            =   1000
            TabIndex        =   11
            Top             =   4290
            Width           =   1350
         End
      End
      Begin VB.Frame Frame1 
         Height          =   5000
         Left            =   6480
         TabIndex        =   13
         Top             =   200
         Width           =   4635
         Begin VB.ListBox ListaEcf 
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
            Height          =   1710
            Left            =   400
            Sorted          =   -1  'True
            TabIndex        =   15
            Top             =   465
            Width           =   3800
         End
         Begin VB.ListBox ListaEcfSelecionado 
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
            Height          =   1710
            Left            =   400
            Sorted          =   -1  'True
            TabIndex        =   19
            Top             =   3075
            Width           =   3800
         End
         Begin VB.CommandButton CmdNenhumEcf 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   2250
            Picture         =   "FrmLivRelEcfMapa.frx":030A
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   2325
            Width           =   350
         End
         Begin VB.CommandButton CmdTodosEcf 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   1890
            Picture         =   "FrmLivRelEcfMapa.frx":04D4
            Style           =   1  'Graphical
            TabIndex        =   16
            Top             =   2325
            Width           =   350
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "ECFS/PDVS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   400
            TabIndex        =   14
            Top             =   210
            Width           =   3800
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   400
            TabIndex        =   18
            Top             =   2820
            Width           =   3795
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   5490
         Top             =   5780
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
         Left            =   6150
         TabIndex        =   21
         ToolTipText     =   "Sair"
         Top             =   5640
         Width           =   4995
         _Version        =   65536
         _ExtentX        =   8819
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelEcfMapa.frx":069E
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   600
         Left            =   390
         TabIndex        =   20
         ToolTipText     =   "Imprimir o Relatório"
         Top             =   5595
         Width           =   4995
         _Version        =   65536
         _ExtentX        =   8819
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelEcfMapa.frx":09B8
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
         Picture         =   "FrmLivRelEcfMapa.frx":0CD2
         FillStyle       =   1
         CaptionStyle    =   1
      End
   End
End
Attribute VB_Name = "FrmLivRelEcfMapa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DatMinSql As String
Dim DatMaxSql As String
Dim DatProxSql As String
Dim Periodo As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Termometro.Visible = False
    Me.Show
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara
    Periodo = MascRet + " A "
    DatMinSql = MascRetSql
    '****************************************************************************************************************************
    For A = 1 To 31
        If Format(CDate(MascRet) + A, "MMYY") <> Format(CDate(MascRet), "MMYY") Then Exit For
        Final = Format(CDate(MascRet) + A, "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = Final: Mascara
    Periodo = Periodo + MascRet
    DatMaxSql = MascRetSql
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = CDate(Final) + 1: Mascara
    DatProxSql = MascRetSql
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEcf.Clear
    ListaEcfSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT NVL(Ecf,'001') AS Ecf FROM VendaEcf "
    SQL = SQL + " WHERE CanceladoOk IS NULL" + Chr(13)
    SQL = SQL + " AND   GerencialOk IS NULL" + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND   Data BETWEEN " + DatMinSql + " AND " + DatMaxSql
    SQL = SQL + " GROUP BY  NVL(Ecf,'001') "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = "SELECT * FROM LivEcf " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Ecf = " + MSqlStr(TblCons("Ecf")) + Chr(13)
            Set TblConsEcf = AbreTabela.SqlSELECT(SQL)
            If TblConsEcf.EOF Then
                Ms = "<<<<<<< NÃO CADASTRADO >>>>>>>"
            Else
                 Ms = MNull(TblConsEcf("Tipo") + "/" + Trim(MNull(TblConsEcf("Modelo"))) + " " + MNull(TblConsEcf("Serial")))
            End If
            Set TblConsEcf = Nothing
            ListaEcf.AddItem (TblCons("Ecf") + "-" + Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    TxtUltPagina = "1"
End Sub
Private Sub CmdImpOK_Click()
    Dim Contabil As Double
    Dim Saldo As Double
    Dim IcmsBase25 As Double
    Dim IcmsBase18 As Double
    Dim IcmsBase12 As Double
    Dim IcmsBase11 As Double
    Dim IcmsBase8 As Double
    Dim IcmsBase7 As Double
    '****************************************************************************************************************************
    If ListaEcfSelecionado.ListCount = 0 Then
        MsgBox UCase("Selecione pelo menos uma Ecf"), vbCritical, "Atenção   !!!"
        ListaEcf.SetFocus
        Exit Sub
    End If
    If OptRel(4).Value = True Then
        ConfCapaItem
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Analisando arquivos ..."
    '****************************************************************************************************************************
    SQL = " SELECT Count(*)  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcfFiscais " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro IN (SELECT Registro FROM VendaEcf" + Chr(13)
    SQL = SQL + "              WHERE " + Chr(13)
    SQL = SQL + "              CanceladoOk IS NULL" + Chr(13)
    SQL = SQL + "              AND " + Chr(13)
    SQL = SQL + "              GerencialOk IS NULL" + Chr(13)
    SQL = SQL + "              AND " + Chr(13)
    SQL = SQL + "              Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + "              AND " + Chr(13)
    SQL = SQL + "              Ecf IN ("
    For A = 0 To ListaEcfSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + MSqlStr(Left(ListaEcfSelecionado.List(A), 3))
    Next A
    SQL = SQL + "              ) " + Chr(13)
    If OptRel(5).Value = True Then
       SQL = SQL + "              AND  Data BETWEEN " + MSqlDat(TblWorkEmp("Data")) + " AND " + MSqlDat(TblWorkEmp("Data"))
    Else
       SQL = SQL + "              AND  Data BETWEEN " + DatMinSql + " AND " + DatMaxSql
    End If
    SQL = SQL + "              ) " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) = 0 Then
        Screen.MousePointer = 0
        MsgBox "Não existe registro para este Filtro", vbExclamation, "Atenção !!!"
        Unload Me
        Exit Sub
    End If
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = TblCons(0) + 1
    '****************************************************************************************************************************
    SQL = "DELETE LivSaida"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA    VARCHAR2(2),"
    SQL = SQL + " PERIODO    VARCHAR2(1024),"
    SQL = SQL + " UltPagina  NUMBER(5))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " (EMPRESA,PERIODO,UltPagina)"
    SQL = SQL + " VALUES ("
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ","
    SQL = SQL + MSqlStr(Periodo) + ","
    SQL = SQL + MSqlStr(Val(TxtUltPagina) - 1) + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE LivEcfMapa"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivEcfMapaRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    On Error GoTo 0
    SQL = " CREATE TABLE  " + "T" + UsuarioCodigo + "_LivEcfMapaRel" + Chr(13)
    SQL = SQL + " NOLOGGING"
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivEcfMapa"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_LivEcfMapaRel ADD (GTInicial NUMBER(18,4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_LivEcfMapaRel ADD (GTFinal   NUMBER(18,4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT  *  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcfFiscais " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro IN (SELECT Registro FROM VendaEcf" + Chr(13)
    SQL = SQL + "              WHERE GerencialOk IS NULL" + Chr(13)
    SQL = SQL + "              AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + "              AND   Ecf IN ("
    For A = 0 To ListaEcfSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + MSqlStr(Left(ListaEcfSelecionado.List(A), 3))
    Next A
    SQL = SQL + "              ) " + Chr(13)
    If OptRel(5).Value = True Then
       SQL = SQL + "              AND  Data BETWEEN " + MSqlDat(TblWorkEmp("Data")) + " AND " + MSqlDat(TblWorkEmp("Data"))
    Else
       SQL = SQL + "              AND  Data BETWEEN " + DatMinSql + " AND " + DatMaxSql
    End If
    SQL = SQL + "              ) " + Chr(13)
    SQL = SQL + " ORDER BY Registro"
    Set TblConsEcfFiscais = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    TblConsEcfFiscais.MoveFirst
    '****************************************************************************************************************************
    Dim Inicial(99, 31) As String
    Dim Final(99, 31) As String
    '****************************************************************************************************************************
    For A = 1 To 99
        For B = 1 To 31
            Inicial(A, B) = "999999"
            Final(A, B) = "000000"
        Next B
    Next A
    AcDesc = ""
    While Not (TblConsEcfFiscais.EOF)
        '************************************************************************************************************************
        Termometro.Value = Termometro.Value + 1: DoEvents
        '************************************************************************************************************************
        If Not (TblConsEcfFiscais.EOF) Then
            '********************************************************************************************************************
            SQL = " SELECT * FROM VendaEcf WHERE Registro = " + MSqlStr(TblConsEcfFiscais("Registro"))
            Set TblConsEcf = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            NumEcf = TblConsEcf("Ecf")
            NumDia = Left(TblConsEcf("Data"), 2)
            NumIni = TblConsEcf("Inicial")
            NumFin = TblConsEcf("Final")
            '********************************************************************************************************************
            If TblConsEcf("Inicial") < Inicial(NumEcf, NumDia) Then Inicial(NumEcf, NumDia) = TblConsEcf("Inicial")
            If TblConsEcf("Final") > Final(NumEcf, NumDia) Then Final(NumEcf, NumDia) = TblConsEcf("Final")
            '********************************************************************************************************************
            GtFinal = TblConsEcf("GtFinal")
            '********************************************************************************************************************
            SQL = " SELECT GtFinal AS GtInicial FROM VendaEcf" + Chr(13)
            SQL = SQL + " WHERE Registro IN (SELECT Registro" + Chr(13)
            SQL = SQL + "                    FROM (" + Chr(13)
            SQL = SQL + "                          SELECT Registro" + Chr(13)
            SQL = SQL + "                          FROM VendaEcf" + Chr(13)
            SQL = SQL + "                          WHERE Empresa = " + MSqlStr(TblConsEcf("Empresa")) + Chr(13)
            SQL = SQL + "                          AND   Ecf = " + MSqlStr(TblConsEcf("Ecf")) + Chr(13)
            SQL = SQL + "                          AND   Data < " + MSqlDat(TblConsEcf("Data")) + Chr(13)
            SQL = SQL + "                          ORDER BY Data DESC" + Chr(13)
            SQL = SQL + "                         )" + Chr(13)
            SQL = SQL + "                    WHERE ROWNUM = 1" + Chr(13)
            SQL = SQL + "                   )"
            Set TblConsEcfAnt = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsEcfAnt.EOF) Then
               GtInicial = TblConsEcfAnt("GtInicial")
            Else
               GtInicial = 0
            End If
            Set TblConsEcfAnt = Nothing
            '********************************************************************************************************************
            SQL = " SELECT * FROM " + "T" + UsuarioCodigo + "_LivEcfMapaRel " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Ecf = " + MSqlStr(TblConsEcf("Ecf")) + Chr(13)
            SQL = SQL + " AND   Dia = " + MSqlStr(Left(TblConsEcf("Data"), 2))
            Set TblConsLivEcfMapa = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            IcmsBase37 = 0: IcmsImposto37 = 0
            If TblConsEcfFiscais("Aliquota") = 37 Then
                IcmsBase37 = TblConsEcfFiscais("IcmsBase")                                                                       'ICMSBASE37
                IcmsImposto37 = TblConsEcfFiscais("IcmsImposto")
            End If
            '********************************************************************************************************************
            IcmsBase27 = 0: IcmsImposto27 = 0
            If TblConsEcfFiscais("Aliquota") = 27 Then
                IcmsBase27 = TblConsEcfFiscais("IcmsBase")                                                                       'ICMSBASE27
                IcmsImposto27 = TblConsEcfFiscais("IcmsImposto")
            End If
            '********************************************************************************************************************
            IcmsBase26 = 0: IcmsImposto26 = 0
            If TblConsEcfFiscais("Aliquota") = 26 Then
                IcmsBase26 = TblConsEcfFiscais("IcmsBase")                                                                       'ICMSBASE26
                IcmsImposto26 = TblConsEcfFiscais("IcmsImposto")
            End If
            '********************************************************************************************************************
            IcmsBase25 = 0: IcmsImposto25 = 0
            If TblConsEcfFiscais("Aliquota") = 25 Then
                IcmsBase25 = TblConsEcfFiscais("IcmsBase")                                                                       'ICMSBASE25
                IcmsImposto25 = TblConsEcfFiscais("IcmsImposto")
            End If
            '********************************************************************************************************************
            IcmsBase19 = 0: IcmsImposto19 = 0
            If TblConsEcfFiscais("Aliquota") = 19 Then
                IcmsBase19 = TblConsEcfFiscais("IcmsBase")                                                                       'ICMSBASE19
                IcmsImposto19 = TblConsEcfFiscais("IcmsImposto")
            End If
            '********************************************************************************************************************
            IcmsBase18 = 0: IcmsImposto18 = 0
            If TblConsEcfFiscais("Aliquota") = 18 Then
                IcmsBase18 = TblConsEcfFiscais("IcmsBase")                                                                       'ICMSBASE18
                IcmsImposto18 = TblConsEcfFiscais("IcmsImposto")
            End If
            '********************************************************************************************************************
            IcmsBase13 = 0: IcmsImposto13 = 0
            If TblConsEcfFiscais("Aliquota") = 13 Then
                IcmsBase13 = TblConsEcfFiscais("IcmsBase")                                                                       'ICMSBASE13
                IcmsImposto13 = TblConsEcfFiscais("IcmsImposto")
            End If
            '********************************************************************************************************************
            IcmsBase12 = 0: IcmsImposto12 = 0
            If TblConsEcfFiscais("Aliquota") = 12 Then
                IcmsBase12 = TblConsEcfFiscais("IcmsBase")                                                                       'ICMSBASE12
                IcmsImposto12 = TblConsEcfFiscais("IcmsImposto")
            End If
            '********************************************************************************************************************
            IcmsBase11 = 0: IcmsImposto11 = 0
            If TblConsEcfFiscais("Aliquota") = 11 Then
                IcmsBase11 = TblConsEcfFiscais("IcmsBase")                                                                       'ICMSBASE11
                IcmsImposto11 = TblConsEcfFiscais("IcmsImposto")
            End If
            '********************************************************************************************************************
            IcmsBase8 = 0: IcmsImposto8 = 0
            If Int(TblConsEcfFiscais("Aliquota")) = 8 Then
                IcmsBase8 = TblConsEcfFiscais("IcmsBase")                                                                        'ICMSBASE8.40
                IcmsImposto8 = TblConsEcfFiscais("IcmsImposto")
            End If
            '********************************************************************************************************************
            IcmsBase7 = 0: IcmsImposto7 = 0
            If TblConsEcfFiscais("Aliquota") = 7 Then
                IcmsBase7 = TblConsEcfFiscais("IcmsBase")                                                                        'ICMSBASE7
                IcmsImposto7 = TblConsEcfFiscais("IcmsImposto")
            End If
            '********************************************************************************************************************
            Desconto = 0
            Cancelado = 0
            DescontoRateio = 0
            '********************************************************************************************************************
            If TblConsLivEcfMapa.EOF Then
                '****************************************************************************************************************
                If AcDesc <> TblConsEcfFiscais("Registro") Then
                    SQL = "SELECT SUM(Desconto) AS Desconto,SUM(DescontoRateio) AS DescontoRateio FROM VendaEcf " + Chr(13)
                    SQL = SQL + " WHERE CanceladoOk IS NULL" + Chr(13)
                    SQL = SQL + " AND   GerencialOk IS NULL" + Chr(13)
                    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + " AND   Ecf = " + MSqlStr(TblConsEcf("Ecf")) + Chr(13)
                    SQL = SQL + " AND   Data = " + MSqlDat(TblConsEcf("Data"))
                    Set TblConsLivEcfDesconto = AbreTabela.SqlSELECT(SQL)
                    Desconto = MVal(TblConsLivEcfDesconto("Desconto"))
                    DescontoRateio = MVal(TblConsLivEcfDesconto("DescontoRateio"))
                    Set TblConsLivEcfDesconto = Nothing
                    '************************************************************************************************************
                    SQL = "SELECT SUM(Cancelado) AS Cancelado FROM VendaEcf " + Chr(13)
                    SQL = SQL + " WHERE GerencialOk IS NULL" + Chr(13)
                    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + " AND   Ecf = " + MSqlStr(TblConsEcf("Ecf")) + Chr(13)
                    SQL = SQL + " AND   Data = " + MSqlDat(TblConsEcf("Data"))
                    Set TblConsLivEcfCancelado = AbreTabela.SqlSELECT(SQL)
                    Cancelado = MVal(TblConsLivEcfCancelado("Cancelado"))
                    Set TblConsLivEcfCancelado = Nothing
                    '************************************************************************************************************
                    AcDesc = TblConsEcfFiscais("Registro")
                    '************************************************************************************************************
                End If
                '****************************************************************************************************************
                SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivEcfMapaRel (" + Chr(13)
                SQL = SQL + " Empresa, " + Chr(13)
                SQL = SQL + " Ecf, " + Chr(13)
                SQL = SQL + " Dia, " + Chr(13)
                SQL = SQL + " Inicial, " + Chr(13)
                SQL = SQL + " Final, " + Chr(13)
                SQL = SQL + " GtInicial, " + Chr(13)
                SQL = SQL + " GtFinal, " + Chr(13)
                SQL = SQL + " Cancelado, " + Chr(13)
                SQL = SQL + " Desconto, " + Chr(13)
                SQL = SQL + " Contabil, " + Chr(13)
                SQL = SQL + " IcmsSt, " + Chr(13)
                SQL = SQL + " IcmsIsento, " + Chr(13)
                SQL = SQL + " IcmsOutras, " + Chr(13)
                SQL = SQL + " Icms37, " + Chr(13)
                SQL = SQL + " Imposto37, " + Chr(13)
                SQL = SQL + " Icms27, " + Chr(13)
                SQL = SQL + " Imposto27, " + Chr(13)
                SQL = SQL + " Icms26, " + Chr(13)
                SQL = SQL + " Imposto26, " + Chr(13)
                SQL = SQL + " Icms25, " + Chr(13)
                SQL = SQL + " Imposto25, " + Chr(13)
                SQL = SQL + " Icms19, " + Chr(13)
                SQL = SQL + " Imposto19, " + Chr(13)
                SQL = SQL + " Icms18, " + Chr(13)
                SQL = SQL + " Imposto18, " + Chr(13)
                SQL = SQL + " Icms13, " + Chr(13)
                SQL = SQL + " Imposto13, " + Chr(13)
                SQL = SQL + " Icms12, " + Chr(13)
                SQL = SQL + " Imposto12, " + Chr(13)
                SQL = SQL + " Icms11, " + Chr(13)
                SQL = SQL + " Imposto11, " + Chr(13)
                SQL = SQL + " Icms8, " + Chr(13)
                SQL = SQL + " Imposto8, " + Chr(13)
                SQL = SQL + " Icms7, " + Chr(13)
                SQL = SQL + " Imposto7, " + Chr(13)
                SQL = SQL + " Anterior," + Chr(13)
                SQL = SQL + " Atual,"
                SQL = SQL + " DescontoRateio)" + Chr(13)
                SQL = SQL + " VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                           'EMPRESA
                SQL = SQL + MSqlStr(TblConsEcf("Ecf")) + ", " + Chr(13)                                               'ECF
                SQL = SQL + MSqlStr(Left(TblConsEcf("Data"), 2)) + ", " + Chr(13)                                     'DIA
                SQL = SQL + MSqlStr(TblConsEcf("Inicial")) + ", " + Chr(13)                                           'NUMERACAOINICIAL
                SQL = SQL + MSqlStr(TblConsEcf("Final")) + ", " + Chr(13)                                             'NUMERACAOFINAL
                SQL = SQL + MSqlNum(GtInicial) + ", " + Chr(13)                                                       'GTINICIAL
                SQL = SQL + MSqlNum(GtFinal) + ", " + Chr(13)                                                         'GTFINAL
                '****************************************************************************************************************
                Contabil = MVal(TblConsEcfFiscais("IcmsBase")) + MVal(TblConsEcfFiscais("IcmsIsento")) + MVal(TblConsEcfFiscais("IcmsOutras")) + MVal(TblConsEcfFiscais("IpiCredito"))
                '****************************************************************************************************************
                SQL = SQL + MSqlNum(Cancelado) + ", " + Chr(13)                                                       'CANCELADO
                SQL = SQL + MSqlNum(Desconto) + ", " + Chr(13)                                                        'DESCONTO
                SQL = SQL + MSqlNum(Contabil) + ", " + Chr(13)                                                        'CONTABIL
                SQL = SQL + MSqlNum(TblConsEcfFiscais("IcmsSt")) + ", " + Chr(13)                                     'ICMSST
                SQL = SQL + MSqlNum(TblConsEcfFiscais("IcmsIsento")) + ", " + Chr(13)                                 'ICMSIsento
                SQL = SQL + MSqlNum(TblConsEcfFiscais("IcmsOutras")) + ", " + Chr(13)                                 'ICMSOutras
                '****************************************************************************************************************
                SQL = SQL + MSqlNum(IcmsBase37) + ", " + Chr(13)
                SQL = SQL + MSqlNum(IcmsImposto37) + ", " + Chr(13)                                                   'ImpostoICMSBASE37
                '****************************************************************************************************************
                SQL = SQL + MSqlNum(IcmsBase27) + ", " + Chr(13)
                SQL = SQL + MSqlNum(IcmsImposto27) + ", " + Chr(13)                                                   'ImpostoICMSBASE27
                '****************************************************************************************************************
                SQL = SQL + MSqlNum(IcmsBase26) + ", " + Chr(13)
                SQL = SQL + MSqlNum(IcmsImposto26) + ", " + Chr(13)                                                   'ImpostoICMSBASE26
                '****************************************************************************************************************
                SQL = SQL + MSqlNum(IcmsBase25) + ", " + Chr(13)
                SQL = SQL + MSqlNum(IcmsImposto25) + ", " + Chr(13)                                                   'ImpostoICMSBASE25
                '****************************************************************************************************************
                SQL = SQL + MSqlNum(IcmsBase19) + ", " + Chr(13)
                SQL = SQL + MSqlNum(IcmsImposto19) + ", " + Chr(13)                                                   'ImpostoICMSBASE19
                '****************************************************************************************************************
                SQL = SQL + MSqlNum(IcmsBase18) + ", " + Chr(13)
                SQL = SQL + MSqlNum(IcmsImposto18) + ", " + Chr(13)                                                   'ImpostoICMSBASE18
                '****************************************************************************************************************
                SQL = SQL + MSqlNum(IcmsBase13) + ", " + Chr(13)
                SQL = SQL + MSqlNum(IcmsImposto13) + ", " + Chr(13)                                                   'ImpostoICMSBASE13
                '****************************************************************************************************************
                SQL = SQL + MSqlNum(IcmsBase12) + ", " + Chr(13)
                SQL = SQL + MSqlNum(IcmsImposto12) + ", " + Chr(13)                                                   'ImpostoICMSBASE12
                '****************************************************************************************************************
                SQL = SQL + MSqlNum(IcmsBase11) + ", " + Chr(13)
                SQL = SQL + MSqlNum(IcmsImposto11) + ", " + Chr(13)                                                   'ImpostoICMSBASE11
                '****************************************************************************************************************
                SQL = SQL + MSqlNum(IcmsBase8) + ", " + Chr(13)
                SQL = SQL + MSqlNum(IcmsImposto8) + ", " + Chr(13)                                                    'ImpostoICMSBASE8
                '****************************************************************************************************************
                SQL = SQL + MSqlNum(IcmsBase7) + ", " + Chr(13)
                SQL = SQL + MSqlNum(IcmsImposto7) + ", " + Chr(13)                                                    'ImpostoICMSBASE7
                '****************************************************************************************************************
                SQL = SQL + MSqlNum(Anterior) + ", " + Chr(13)                                                        'ANTERIOR
                SQL = SQL + MSqlNum(Atual) + ", " + Chr(13)                                                           'ATUAL
                '****************************************************************************************************************
                SQL = SQL + MSqlNum(DescontoRateio) + ") "                                                            'DESCONTORATEIO
                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = "UPDATE " + "T" + UsuarioCodigo + "_LivEcfMapaRel SET " + Chr(13)
                Contabil = MVal(TblConsEcfFiscais("IcmsBase")) + MVal(TblConsEcfFiscais("IcmsIsento")) + MVal(TblConsEcfFiscais("IcmsOutras")) + MVal(TblConsEcfFiscais("IpiCredito"))
                SQL = SQL + " Contabil = Contabil + " + MSqlNum(Contabil) + ", " + Chr(13)                            'CONTABIL
                SQL = SQL + " Cancelado = Cancelado + " + MSqlNum(Cancelado) + ", " + Chr(13)                         'CANCELADO
                SQL = SQL + " Desconto = Desconto + " + MSqlNum(Desconto) + ", " + Chr(13)                            'DESCONTO
                SQL = SQL + " IcmsSt = IcmsSt + " + MSqlNum(TblConsEcfFiscais("IcmsSt")) + ", " + Chr(13)             'ICMSST
                SQL = SQL + " IcmsIsento = IcmsIsento + " + MSqlNum(TblConsEcfFiscais("IcmsIsento")) + ", " + Chr(13) 'ICMSIsento
                SQL = SQL + " IcmsOutras = IcmsOutras + " + MSqlNum(TblConsEcfFiscais("IcmsOutras")) + ", " + Chr(13) 'ICMSOutras
                '****************************************************************************************************************
                SQL = SQL + " Icms37 = Icms37 + " + MSqlNum(IcmsBase37) + ", " + Chr(13)
                SQL = SQL + " Imposto37 = Imposto37 + " + MSqlNum(IcmsImposto37) + ", " + Chr(13)                      'ImpostoICMSBASE37
                '****************************************************************************************************************
                SQL = SQL + " Icms27 = Icms27 + " + MSqlNum(IcmsBase27) + ", " + Chr(13)
                SQL = SQL + " Imposto27 = Imposto27 + " + MSqlNum(IcmsImposto27) + ", " + Chr(13)                      'ImpostoICMSBASE27
                '****************************************************************************************************************
                SQL = SQL + " Icms26 = Icms26 + " + MSqlNum(IcmsBase26) + ", " + Chr(13)
                SQL = SQL + " Imposto26 = Imposto26 + " + MSqlNum(IcmsImposto26) + ", " + Chr(13)                      'ImpostoICMSBASE26
                '****************************************************************************************************************
                SQL = SQL + " Icms25 = Icms25 + " + MSqlNum(IcmsBase25) + ", " + Chr(13)
                SQL = SQL + " Imposto25 = Imposto25 + " + MSqlNum(IcmsImposto25) + ", " + Chr(13)                      'ImpostoICMSBASE25
                '****************************************************************************************************************
                SQL = SQL + " Icms19 = Icms19 + " + MSqlNum(IcmsBase19) + ", " + Chr(13)
                SQL = SQL + " Imposto19 = Imposto19 + " + MSqlNum(IcmsImposto19) + ", " + Chr(13)                      'ImpostoICMSBASE19
                '****************************************************************************************************************
                SQL = SQL + " Icms18 = Icms18 + " + MSqlNum(IcmsBase18) + ", " + Chr(13)
                SQL = SQL + " Imposto18 = Imposto18 + " + MSqlNum(IcmsImposto18) + ", " + Chr(13)                      'ImpostoICMSBASE18
                '****************************************************************************************************************
                SQL = SQL + " Icms13 = Icms13 + " + MSqlNum(IcmsBase13) + ", " + Chr(13)
                SQL = SQL + " Imposto13 = Imposto13 + " + MSqlNum(IcmsImposto13) + ", " + Chr(13)                      'ImpostoICMSBASE13
                '****************************************************************************************************************
                SQL = SQL + " Icms12 = Icms12 + " + MSqlNum(IcmsBase12) + ", " + Chr(13)
                SQL = SQL + " Imposto12 = Imposto12 + " + MSqlNum(IcmsImposto12) + ", " + Chr(13)                      'ImpostoICMSBASE12
                '****************************************************************************************************************
                SQL = SQL + " Icms11 = Icms11 + " + MSqlNum(IcmsBase11) + ", " + Chr(13)
                SQL = SQL + " Imposto11 = Imposto11 + " + MSqlNum(IcmsImposto11) + ", " + Chr(13)                      'ImpostoICMSBASE11
                '****************************************************************************************************************
                SQL = SQL + " Icms8 = Icms8 + " + MSqlNum(IcmsBase8) + ", " + Chr(13)
                SQL = SQL + " Imposto8 = Imposto8 + " + MSqlNum(IcmsImposto8) + ", " + Chr(13)                         'ImpostoICMSBASE8
                '****************************************************************************************************************
                SQL = SQL + " Icms7 = Icms7 + " + MSqlNum(IcmsBase7) + ", " + Chr(13)
                SQL = SQL + " Imposto7 = Imposto7 + " + MSqlNum(IcmsImposto7) + ", " + Chr(13)                         'ImpostoICMSBASE7
                '****************************************************************************************************************
                SQL = SQL + " DescontoRateio = DescontoRateio + " + MSqlNum(DescontoRateio) + Chr(13)                  'DESCONTORATEIO
                '****************************************************************************************************************
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Ecf = " + MSqlStr(TblConsEcf("Ecf")) + Chr(13)
                SQL = SQL + " AND   Dia = " + MSqlStr(Left(TblConsEcf("Data"), 2))
                AbreTabela.SqlSELECT (SQL)
            End If
            '********************************************************************************************************************
            Set TblConsEcf = Nothing
            Set TblConsLivEcfMapa = Nothing
            '********************************************************************************************************************
        End If
        TblConsEcfFiscais.MoveNext
    Wend
    Set TblConsEcfFiscais = Nothing
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Max
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = 31
    '****************************************************************************************************************************
    SQL = "SELECT Empresa,Ecf FROM " + "T" + UsuarioCodigo + "_LivEcfMapaRel"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            For Dia = 1 To Val(Left(MDataUlt(Format(TblWorkEmp("Data"), "MMYY")), 2))
                SQL = "SELECT Empresa,Ecf,Dia FROM " + "T" + UsuarioCodigo + "_LivEcfMapaRel" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblCons("Empresa")) + Chr(13)
                SQL = SQL + " AND   Ecf = " + MSqlStr(TblCons("Ecf")) + Chr(13)
                SQL = SQL + " AND   Dia = " + MSqlStr(MFormat(Dia, "##"))
                Set TblConsDia = AbreTabela.SqlSELECT(SQL)
                If TblConsDia.EOF Then
                    SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivEcfMapaRel (" + Chr(13)
                    SQL = SQL + " Empresa, " + Chr(13)
                    SQL = SQL + " Ecf, " + Chr(13)
                    SQL = SQL + " Dia, " + Chr(13)
                    SQL = SQL + " Inicial, " + Chr(13)
                    SQL = SQL + " Final, " + Chr(13)
                    SQL = SQL + " Cancelado, " + Chr(13)
                    SQL = SQL + " Desconto, " + Chr(13)
                    SQL = SQL + " Contabil, " + Chr(13)
                    SQL = SQL + " IcmsSt, " + Chr(13)
                    SQL = SQL + " IcmsIsento, " + Chr(13)
                    SQL = SQL + " IcmsOutras, " + Chr(13)
                    SQL = SQL + " Icms37, " + Chr(13)
                    SQL = SQL + " Imposto37, " + Chr(13)
                    SQL = SQL + " Icms27, " + Chr(13)
                    SQL = SQL + " Imposto27, " + Chr(13)
                    SQL = SQL + " Icms26, " + Chr(13)
                    SQL = SQL + " Imposto26, " + Chr(13)
                    SQL = SQL + " Icms25, " + Chr(13)
                    SQL = SQL + " Imposto25, " + Chr(13)
                    SQL = SQL + " Icms19, " + Chr(13)
                    SQL = SQL + " Imposto19, " + Chr(13)
                    SQL = SQL + " Icms18, " + Chr(13)
                    SQL = SQL + " Imposto18, " + Chr(13)
                    SQL = SQL + " Icms13, " + Chr(13)
                    SQL = SQL + " Imposto13, " + Chr(13)
                    SQL = SQL + " Icms12, " + Chr(13)
                    SQL = SQL + " Imposto12, " + Chr(13)
                    SQL = SQL + " Icms11, " + Chr(13)
                    SQL = SQL + " Imposto11, " + Chr(13)
                    SQL = SQL + " Icms7, " + Chr(13)
                    SQL = SQL + " Imposto7, " + Chr(13)
                    SQL = SQL + " Icms8, " + Chr(13)
                    SQL = SQL + " Imposto8, " + Chr(13)
                    SQL = SQL + " Anterior," + Chr(13)
                    SQL = SQL + " Atual," + Chr(13)
                    SQL = SQL + " DescontoRateio)" + Chr(13)
                    SQL = SQL + " VALUES (" + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Empresa")) + ", " + Chr(13)                                        'EMPRESA
                    SQL = SQL + MSqlStr(TblCons("Ecf")) + ", " + Chr(13)                                            'ECF
                    SQL = SQL + MSqlStr(MFormat(Dia, "##")) + ", " + Chr(13)                                        'DIA
                    SQL = SQL + MSqlStr("000000") + ", " + Chr(13)                                                  'NUMERACAOINICIAL
                    SQL = SQL + MSqlStr("000000") + ", " + Chr(13)                                                  'NUMERACAOFINAL
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                                         'CANCELADO
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                                         'DESCONTO
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                                         'CONTABIL
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                                         'ICMSST
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                                         'ICMSIsento
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                                         'ICMSOutras
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                                         'ImpostoICMSBASE37
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                                         'ImpostoICMSBASE27
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                                         'ImpostoICMSBASE26
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                                         'ImpostoICMSBASE25
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                                         'ImpostoICMSBASE19
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                                         'ImpostoICMSBASE18
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                                         'ImpostoICMSBASE13
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                                         'ImpostoICMSBASE12
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                                         'ImpostoICMSBASE11
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                                         'ImpostoICMSBASE8
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                                         'ImpostoICMSBASE7
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                                         'ANTERIOR
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                                         'ATUAL
                    SQL = SQL + MSqlNum(0) + ") " + Chr(13)                                                         'DESCONTORATEIO
                    AbreTabela.SqlSELECT (SQL)
                End If
                Set TblConsDia = Nothing
            Next Dia
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If OptRel(5).Value = False Then
        SQL = " SELECT * FROM " + "T" + UsuarioCodigo + "_LivEcfMapaRel "
        SQL = SQL + " ORDER BY "
        SQL = SQL + " Empresa ,Ecf , Dia"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TblCons.MoveFirst
        '****************************************************************************************************************************
        Ac = ""
        While Not (TblCons.EOF)
            Termometro.Value = Val(TblCons("Dia"))
            If Ac <> TblCons("Ecf") Then
                If Ac <> "" Then GoSub AjustaSaldo
                Termometro.Value = 31
                '********************************************************************************************************************
                Me.Caption = "Totalizando Acumulados da ECF   " + TblCons("Ecf") + " ..."
                '********************************************************************************************************************
                SQL = "SELECT Saldo AS Saldo FROM LivEcfSaldo " + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Ecf = " + MSqlStr(TblCons("Ecf")) + Chr(13)
                SQL = SQL + " AND   Data = " + DatMinSql
                Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
                If TblConsSdo.EOF Then
                    Saldo = 0
                    Anterior = 0
                Else
                    Saldo = TblConsSdo("Saldo")
                    Anterior = TblConsSdo("Saldo")
                End If
                Set TblConsSdo = Nothing
                '********************************************************************************************************************
                Ac = TblCons("Ecf")
            End If
            '************************************************************************************************************************
            SQL = "SELECT GtFinal, VendaBruta FROM VendaECF" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Ecf = " + MSqlStr(TblCons("Ecf")) + Chr(13)
            SQL = SQL + " AND   Data = " + MSqlDat(TblCons("Dia") + "/" + Format(TblWorkEmp("Data"), "MM/YYYY"))
            Set TblConsAux = AbreTabela.SqlSELECT(SQL)
            '************************************************************************************************************************
            Anterior = MVal(TblConsAux("GtFinal")) - MVal(TblConsAux("VendaBruta"))
            Saldo = MVal(TblConsAux("GtFinal"))
            Set TblConsAux = Nothing
            '************************************************************************************************************************
            SQL = "UPDATE " + "T" + UsuarioCodigo + "_LivEcfMapaRel SET " + Chr(13)
            SQL = SQL + " Contabil = Contabil  " + ", " + Chr(13)                                                  'CANCELADO
            If ChkDesconto.Value = 0 Then
               Saldo = Saldo + TblCons("Desconto") + TblCons("DescontoRateio")
            Else
               Saldo = Saldo + TblCons("Desconto") - TblCons("DescontoRateio")
            End If
            SQL = SQL + " Anterior = " + MSqlNum(Anterior) + ", " + Chr(13)                                             'ANTERIOR
            SQL = SQL + " Atual = " + MSqlNum(Saldo) + "  " + Chr(13)                                                   'ATUAL
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Ecf = " + MSqlStr(TblCons("Ecf")) + Chr(13)
            SQL = SQL + " AND   Dia  = " + MSqlStr(TblCons("Dia"))
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = "DELETE LivEcfSaldo " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Ecf = " + MSqlStr(TblCons("Ecf")) + Chr(13)
            SQL = SQL + " AND   Data = " + DatProxSql
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = "INSERT INTO  LivEcfSaldo (Empresa, Ecf , Data , Saldo) " + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
            SQL = SQL + MSqlStr(TblCons("Ecf")) + "," + Chr(13)
            SQL = SQL + DatProxSql + "," + Chr(13)
            SQL = SQL + MSqlNum(Saldo) + ")" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            TblCons.MoveNext
        Wend
        If Ac <> "" Then GoSub AjustaSaldo
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
        SQL = "SELECT ROWID ,Ecf,Dia FROM " + "T" + UsuarioCodigo + "_LivEcfMapaRel ORDER BY Ecf , Dia "
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                NumEcfs = TblCons("Ecf")
                NumDia = TblCons("Dia")
                SQL = "UPDATE " + "T" + UsuarioCodigo + "_LivEcfMapaRel SET"
                SQL = SQL + " Inicial = " + MSqlStr(MFormat(Inicial(NumEcf, NumDia) - 1, "######")) + ","
                SQL = SQL + " Final = " + MSqlStr(MFormat(Final(NumEcf, NumDia) + 1, "######"))
                SQL = SQL + " WHERE ROWID = " + MSqlStr(TblCons("ROWID"))
                AbreTabela.SqlSELECT (SQL)
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    Termometro.Visible = False
    DoEvents
    '****************************************************************************************************************************
    If OptRel(5).Value = True Then
        SQL = "DELETE LivEcfMapaRel " + Chr(13)
        SQL = SQL + " WHERE Dia <> " + MSqlStr(Format(TblWorkEmp("Data"), "DD"))
        AbreTabela.SqlSELECT (SQL)
    End If
    If OptRel(6).Value = True Then
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivEcfMapaTotRel"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivEcfMapaTotRel AS" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + "  Dia," + Chr(13)
        SQL = SQL + "  Empresa," + Chr(13)
        SQL = SQL + "  SUM(Cancelado) AS Cancelado," + Chr(13)
        SQL = SQL + "  SUM(Contabil) AS Contabil," + Chr(13)
        SQL = SQL + "  SUM(IcmsSt) AS  IcmsSt," + Chr(13)
        SQL = SQL + "  SUM(Icms25) AS  Icms25," + Chr(13)
        SQL = SQL + "  SUM(Icms18) AS  Icms18," + Chr(13)
        SQL = SQL + "  SUM(Icms12) AS  Icms12," + Chr(13)
        SQL = SQL + "  SUM(Icms11) AS  Icms11," + Chr(13)
        SQL = SQL + "  SUM(Icms7) AS Icms7," + Chr(13)
        SQL = SQL + "  SUM(Anterior) AS Anterior," + Chr(13)
        SQL = SQL + "  SUM(Atual) AS Atual," + Chr(13)
        SQL = SQL + "  SUM(IcmsIsento) AS  IcmsIsento," + Chr(13)
        SQL = SQL + "  SUM(Imposto25) AS Imposto25," + Chr(13)
        SQL = SQL + "  SUM(Imposto18) AS Imposto18," + Chr(13)
        SQL = SQL + "  SUM(Imposto12) AS Imposto12," + Chr(13)
        SQL = SQL + "  SUM(Imposto11) AS Imposto11," + Chr(13)
        SQL = SQL + "  SUM(Imposto7) AS Imposto7," + Chr(13)
        SQL = SQL + "  SUM(Desconto) AS Desconto," + Chr(13)
        SQL = SQL + "  SUM(DescontoRateio) AS  DescontoRateio," + Chr(13)
        SQL = SQL + "  SUM(IcmsOutras) AS  IcmsOutras," + Chr(13)
        SQL = SQL + "  SUM(Icms8) AS Icms8," + Chr(13)
        SQL = SQL + "  SUM(Imposto8) AS Imposto8," + Chr(13)
        SQL = SQL + "  SUM(Imposto13) AS Imposto13," + Chr(13)
        SQL = SQL + "  SUM(Icms13) AS  Icms13," + Chr(13)
        SQL = SQL + "  SUM(Imposto19) AS Imposto19," + Chr(13)
        SQL = SQL + "  SUM(Icms19) AS  Icms19," + Chr(13)
        SQL = SQL + "  SUM(Imposto26) AS Imposto26," + Chr(13)
        SQL = SQL + "  SUM(Icms26) AS  Icms26," + Chr(13)
        SQL = SQL + "  SUM(Icms27) AS  Icms27," + Chr(13)
        SQL = SQL + "  SUM(Imposto27) AS Imposto27," + Chr(13)
        SQL = SQL + "  SUM(Icms37) AS  Icms37," + Chr(13)
        SQL = SQL + "  SUM(Imposto37) AS Imposto37" + Chr(13)
        SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivEcfMapaRel" + Chr(13)
        SQL = SQL + " GROUP BY Empresa,Dia" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    If OptRel(0).Value = True Then Imprimir.ReportFileName = CaminhoRelatorio + "LivEcfMapa.rpt"
    If OptRel(1).Value = True Then Imprimir.ReportFileName = CaminhoRelatorio + "LivEcfMapaLivro.rpt"
    If OptRel(2).Value = True Then Imprimir.ReportFileName = CaminhoRelatorio + "LivEcfMapaResumo.rpt"
    If OptRel(3).Value = True Then Imprimir.ReportFileName = CaminhoRelatorio + "LivEcfMapaConf.rpt"
    If OptRel(5).Value = True Then Imprimir.ReportFileName = CaminhoRelatorio + "LivEcfMapaDir.rpt"
    If OptRel(6).Value = True Then Imprimir.ReportFileName = CaminhoRelatorio + "LivEcfMapaTot.rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    Imprimir.WindowTitle = "Registro de Saidas - " + Titulo
    '****************************************************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    Screen.MousePointer = 0
    Exit Sub
AjustaSaldo:
    If OptRel(5).Value = True Then Return
    Mes = Val(Mid(Format(TblWorkEmp("Data"), "DDMMYY"), 3, 2))
    Ano = Val(Mid(Format(TblWorkEmp("Data"), "DDMMYY"), 5, 2))
    Mes = Mes + 1
    If Mes = 13 Then Mes = 1: Ano = Ano + 1
    DataBase = "01/" + Right("00" + CStr(Mes), 2) + "/20" + Right("00" + CStr(Ano), 2)
    MascTip = "##/##/####": MascCpo = DataBase: Mascara: DataBaseSql = MascRetSql
    '****************************************************************************************************************************
    SQL = "DELETE LivEcfSaldo " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Ecf = " + MSqlStr(Ac) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Data = " + DataBaseSql
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO  LivEcfSaldo (Empresa, Ecf , Data , Saldo) " + Chr(13)
    SQL = SQL + " VALUES (" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + MSqlStr(Ac) + "," + Chr(13)
    SQL = SQL + DataBaseSql + "," + Chr(13)
    SQL = SQL + MSqlNum(Saldo) + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Return
End Sub
Private Sub ListaEcf_DblClick()
    Lista = ListaEcf
    If Lista = "" Then Exit Sub
    ListaEcfSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEcf.ListCount - 1
        If ListaEcf.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEcf.List(A)
        End If
    Next A
    ListaEcf.Clear
    For A = 1 To AA
        ListaEcf.AddItem (Cpo(A))
    Next A
    ListaEcf.SetFocus
End Sub
Private Sub ListaEcfSelecionado_DblClick()
    Lista = ListaEcfSelecionado
    If Lista = "" Then Exit Sub
    ListaEcf.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEcfSelecionado.ListCount - 1
        If ListaEcfSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEcfSelecionado.List(A)
        End If
    Next A
    ListaEcfSelecionado.Clear
    For A = 1 To AA
        ListaEcfSelecionado.AddItem (Cpo(A))
    Next A
    ListaEcfSelecionado.SetFocus
End Sub
Private Sub CmdTodosEcf_Click()
    For A = 0 To ListaEcf.ListCount - 1
        ListaEcfSelecionado.AddItem (ListaEcf.List(A))
    Next A
    ListaEcf.Clear
    ListaEcfSelecionado.SetFocus
End Sub
Private Sub CmdNenhumEcf_Click()
    For A = 0 To ListaEcfSelecionado.ListCount - 1
        ListaEcf.AddItem (ListaEcfSelecionado.List(A))
    Next A
    ListaEcfSelecionado.Clear
    ListaEcf.SetFocus
End Sub

Private Sub OptRel_Click(Index As Integer)
    If Index = 6 Then
       CmdTodosEcf_Click
    End If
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
Private Sub ConfCapaItem()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Analisando arquivos ..."
    '****************************************************************************************************************************
    SQL = " SELECT *" + Chr(13)
    SQL = SQL + " FROM (SELECT CAPA.REGISTRO," + Chr(13)
    SQL = SQL + "              SUM(CAPA.CONTABIL - ITEM.CONTABIL) AS DIFCONTABIL," + Chr(13)
    SQL = SQL + "              SUM(CAPA.TOTAL - ITEM.TOTAL) AS DIFTOTAL," + Chr(13)
    SQL = SQL + "              SUM(CAPA.DESCONTO - ITEM.DESCONTO) AS DIFDESCONTO," + Chr(13)
    SQL = SQL + "              SUM(CAPA.CANCELADO - ITEM.CANCELADO) AS DIFCANCELADO" + Chr(13)
    SQL = SQL + "         FROM (SELECT REGISTRO," + Chr(13)
    SQL = SQL + "                      VALORCONTABIL  AS CONTABIL," + Chr(13)
    SQL = SQL + "                      VALORTOTAL     AS TOTAL," + Chr(13)
    SQL = SQL + "                      DESCONTORATEIO AS DESCONTO," + Chr(13)
    SQL = SQL + "                      CANCELADO      AS CANCELADO" + Chr(13)
    SQL = SQL + "                 FROM VENDAECF" + Chr(13)
    SQL = SQL + "                WHERE EMPRESA = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                  AND DATA BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + "                  AND ECF IN ("
    For A = 0 To ListaEcfSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + MSqlStr(Left(ListaEcfSelecionado.List(A), 3))
    Next A
    SQL = SQL + ")"
    SQL = SQL + ") CAPA" + Chr(13)
    SQL = SQL + "              ,(SELECT CI.REGISTRO," + Chr(13)
    SQL = SQL + "                       SUM(CI.TOTAL) AS CONTABIL," + Chr(13)
    SQL = SQL + "                       SUM(CI.TOTAL + CI.DESCONTO + CI.CANCELADOS) AS TOTAL," + Chr(13)
    SQL = SQL + "                       SUM(CI.DESCONTO) AS DESCONTO," + Chr(13)
    SQL = SQL + "                       SUM(CI.CANCELADOS) AS CANCELADO" + Chr(13)
    SQL = SQL + "                  FROM VENDAECFCUPOM CI," + Chr(13)
    SQL = SQL + "                       VENDAECF     CA" + Chr(13)
    SQL = SQL + "                 WHERE CA.EMPRESA = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                   AND DATA BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + "                   AND CA.ECF IN ("
    For A = 0 To ListaEcfSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + MSqlStr(Left(ListaEcfSelecionado.List(A), 3))
    Next A
    SQL = SQL + ")" + Chr(13)
    SQL = SQL + "                   AND CI.REGISTRO = CA.REGISTRO" + Chr(13)
    SQL = SQL + "              GROUP BY CI.REGISTRO) ITEM" + Chr(13)
    SQL = SQL + "  WHERE CAPA.Registro = Item.Registro" + Chr(13)
    SQL = SQL + "  GROUP BY CAPA.REGISTRO)" + Chr(13)
    If ChkCancelado.Value = 1 Then
       SQL = SQL + " WHERE (DIFCONTABIL <> 0 Or DIFTOTAL <> 0 Or DIFDESCONTO <> 0 Or DIFCANCELADO <> 0)" + Chr(13)
    Else
        SQL = SQL + " WHERE (DIFCONTABIL <> 0 Or DIFDESCONTO <> 0 Or DIFTOTAL <> DIFCANCELADO)" + Chr(13)
    End If
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If (TblCons.EOF) Then
        MsgBox "Para AS ECFs selecionadas não foram encontradas diferenças entre capa e itens!!!", vbExclamation, "Atenção !!!"
        Screen.MousePointer = 0
        Exit Sub
    End If
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivEcfDifRel"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivEcfDifRel"
    SQL = SQL + " ("
    SQL = SQL + " Registro        VARCHAR2(8)," + Chr(13)
    SQL = SQL + " Empresa         VARCHAR2(2)," + Chr(13)
    SQL = SQL + " Ecf             VARCHAR2(3)," + Chr(13)
    SQL = SQL + " Tipo            VARCHAR2(1)," + Chr(13)
    SQL = SQL + " Data            Date," + Chr(13)
    SQL = SQL + " ValorContabil   NUMBER(16,4)," + Chr(13)
    SQL = SQL + " ValorTotal      NUMBER(16,4)," + Chr(13)
    SQL = SQL + " Cancelados      NUMBER(16,4)," + Chr(13)
    SQL = SQL + " Desconto        NUMBER(16,4)," + Chr(13)
    SQL = SQL + " DifValContabil  NUMBER(16,4)," + Chr(13)
    SQL = SQL + " DifValTotal     NUMBER(16,4)," + Chr(13)
    SQL = SQL + " DifValCancelado NUMBER(16,4)," + Chr(13)
    SQL = SQL + " DifValDesconto  NUMBER(16,4))" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Me.Caption = "BUSCANDO REGISTRO = " + TblCons("Registro")
            SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivEcfDifRel (Registro, Empresa, Ecf, Tipo, Data, ValorContabil, ValorTotal, Cancelados, Desconto, DifValContabil, DifValTotal, DifValDesconto, DifValCancelado) " + Chr(13)
            SQL = SQL + " SELECT REGISTRO," + Chr(13)
            SQL = SQL + " EMPRESA," + Chr(13)
            SQL = SQL + " Ecf," + Chr(13)
            SQL = SQL + " 'C'," + Chr(13)
            SQL = SQL + " DATA," + Chr(13)
            SQL = SQL + " VALORCONTABIL," + Chr(13)
            SQL = SQL + " VALORTOTAL," + Chr(13)
            SQL = SQL + " CANCELADO," + Chr(13)
            SQL = SQL + " DESCONTORATEIO," + Chr(13)
            SQL = SQL + " " + MSqlNum(TblCons("DifContabil")) + ", " + Chr(13)
            SQL = SQL + " " + MSqlNum(TblCons("DifTotal")) + ", " + Chr(13)
            SQL = SQL + " " + MSqlNum(TblCons("DifDesconto")) + ", " + Chr(13)
            SQL = SQL + " " + MSqlNum(TblCons("DifCancelado")) + Chr(13)
            SQL = SQL + " From VENDAECF" + Chr(13)
            SQL = SQL + " WHERE REGISTRO = " + MSqlStr(TblCons("Registro")) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivEcfDifRel (Registro, Empresa, Ecf, Tipo, Data, ValorContabil, ValorTotal, Cancelados, Desconto, DifValContabil, DifValTotal, DifValDesconto, DifValCancelado) " + Chr(13)
            SQL = SQL + " SELECT I.REGISTRO," + Chr(13)
            SQL = SQL + "        C.EMPRESA," + Chr(13)
            SQL = SQL + "        C.Ecf," + Chr(13)
            SQL = SQL + "        'I'," + Chr(13)
            SQL = SQL + "        C.DATA," + Chr(13)
            SQL = SQL + "        SUM(I.TOTAL) AS VALORCONTABIL," + Chr(13)
            SQL = SQL + "        SUM(I.TOTAL + I.CANCELADOS + I.DESCONTO) AS VALORTOTAL," + Chr(13)
            SQL = SQL + "        SUM(I.CANCELADOS) AS CANCELADO," + Chr(13)
            SQL = SQL + "        SUM(I.DESCONTO) AS DESCONTO," + Chr(13)
            SQL = SQL + "        0," + Chr(13)
            SQL = SQL + "        0," + Chr(13)
            SQL = SQL + "        0," + Chr(13)
            SQL = SQL + "        0" + Chr(13)
            SQL = SQL + "   FROM VENDAECFCUPOMITEM I," + Chr(13)
            SQL = SQL + "        VENDAECF          C" + Chr(13)
            SQL = SQL + "  WHERE I.REGISTRO = " + MSqlStr(TblCons("Registro"))
            SQL = SQL + "    AND I.REGISTRO = C.REGISTRO" + Chr(13)
            SQL = SQL + " GROUP BY I.REGISTRO," + Chr(13)
            SQL = SQL + "          C.EMPRESA," + Chr(13)
            SQL = SQL + "          C.Ecf," + Chr(13)
            SQL = SQL + "          C.DATA" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            TblCons.MoveNext
        Wend
    End If
    On Error Resume Next
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA    VARCHAR2(2),"
    SQL = SQL + " PERIODO    VARCHAR2(1024),"
    SQL = SQL + " UltPagina  NUMBER(5))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " (EMPRESA,PERIODO,UltPagina)"
    SQL = SQL + " VALUES ("
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ","
    SQL = SQL + MSqlStr(Periodo) + ","
    SQL = SQL + MSqlStr(Val(TxtUltPagina) - 1) + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = Titulo
    Screen.MousePointer = 0
    Termometro.Visible = False
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "LivEcfDif.rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = "Registro de Saidas - " + Titulo
    '****************************************************************************************************************************
    Imprimir.Action = 1
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

