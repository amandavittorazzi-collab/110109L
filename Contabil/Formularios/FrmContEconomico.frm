VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmContEconomico 
   BackColor       =   &H8000000D&
   Caption         =   "Econômico das Análises Financeiras"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11505
   FillColor       =   &H8000000D&
   FillStyle       =   0  'Solid
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H8000000D&
   Icon            =   "FrmContEconomico.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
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
      ForeColor       =   -2147483630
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
      ShadowStyle     =   1
      Begin VB.Frame Frame1 
         Height          =   3855
         Left            =   90
         TabIndex        =   3
         Top             =   270
         Width           =   11265
         Begin VB.TextBox TxtCtaMin 
            Alignment       =   2  'Center
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   7
            Left            =   2000
            MaxLength       =   13
            TabIndex        =   33
            Top             =   2850
            Width           =   1371
         End
         Begin VB.TextBox TxtCtaMax 
            Alignment       =   2  'Center
            Height          =   315
            Index           =   7
            Left            =   3750
            MaxLength       =   13
            TabIndex        =   35
            Top             =   2850
            Width           =   1371
         End
         Begin VB.TextBox TxtCtaMin 
            Alignment       =   2  'Center
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   4
            Left            =   2000
            MaxLength       =   13
            TabIndex        =   21
            Top             =   1800
            Width           =   1371
         End
         Begin VB.TextBox TxtCtaMax 
            Alignment       =   2  'Center
            Height          =   315
            Index           =   4
            Left            =   3750
            MaxLength       =   13
            TabIndex        =   23
            Top             =   1800
            Width           =   1371
         End
         Begin VB.TextBox TxtCtaMin 
            Alignment       =   2  'Center
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   3
            Left            =   2000
            MaxLength       =   13
            TabIndex        =   17
            Top             =   1450
            Width           =   1371
         End
         Begin VB.TextBox TxtCtaMax 
            Alignment       =   2  'Center
            Height          =   315
            Index           =   3
            Left            =   3750
            MaxLength       =   13
            TabIndex        =   19
            Top             =   1450
            Width           =   1371
         End
         Begin VB.TextBox TxtCtaMin 
            Alignment       =   2  'Center
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   1
            Left            =   2000
            MaxLength       =   13
            TabIndex        =   9
            Top             =   750
            Width           =   1371
         End
         Begin VB.TextBox TxtCtaMax 
            Alignment       =   2  'Center
            Height          =   315
            Index           =   1
            Left            =   3750
            MaxLength       =   13
            TabIndex        =   11
            Top             =   750
            Width           =   1371
         End
         Begin VB.TextBox TxtCtaMin 
            Alignment       =   2  'Center
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   6
            Left            =   2000
            MaxLength       =   13
            TabIndex        =   29
            Top             =   2500
            Width           =   1371
         End
         Begin VB.TextBox TxtCtaMax 
            Alignment       =   2  'Center
            Height          =   315
            Index           =   6
            Left            =   3750
            MaxLength       =   13
            TabIndex        =   31
            Top             =   2500
            Width           =   1371
         End
         Begin VB.TextBox TxtCtaMin 
            Alignment       =   2  'Center
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   2
            Left            =   2000
            MaxLength       =   13
            TabIndex        =   13
            Top             =   1100
            Width           =   1371
         End
         Begin VB.TextBox TxtCtaMax 
            Alignment       =   2  'Center
            Height          =   315
            Index           =   2
            Left            =   3750
            MaxLength       =   13
            TabIndex        =   15
            Top             =   1100
            Width           =   1371
         End
         Begin VB.TextBox TxtCtaMin 
            Alignment       =   2  'Center
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   5
            Left            =   2000
            MaxLength       =   13
            TabIndex        =   25
            Top             =   2150
            Width           =   1371
         End
         Begin VB.TextBox TxtCtaMax 
            Alignment       =   2  'Center
            Height          =   315
            Index           =   5
            Left            =   3750
            MaxLength       =   13
            TabIndex        =   27
            Top             =   2150
            Width           =   1371
         End
         Begin VB.TextBox TxtCtaMin 
            Alignment       =   2  'Center
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   0
            Left            =   2000
            MaxLength       =   13
            TabIndex        =   5
            Top             =   400
            Width           =   1371
         End
         Begin VB.TextBox TxtCtaMax 
            Alignment       =   2  'Center
            Height          =   315
            Index           =   0
            Left            =   3750
            MaxLength       =   13
            TabIndex        =   7
            Top             =   400
            Width           =   1371
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   3300
            Left            =   5640
            Picture         =   "FrmContEconomico.frx":030A
            Stretch         =   -1  'True
            Top             =   330
            Width           =   5100
         End
         Begin VB.Label LblTitulo 
            AutoSize        =   -1  'True
            Caption         =   "Resultado antes do I.R.: :"
            Height          =   210
            Index           =   7
            Left            =   150
            TabIndex        =   32
            Top             =   2850
            Width           =   1800
         End
         Begin VB.Label LblA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Index           =   7
            Left            =   3500
            TabIndex        =   34
            Top             =   2850
            Width           =   120
         End
         Begin VB.Label LblTitulo 
            AutoSize        =   -1  'True
            Caption         =   "Patrimonio Liquido :"
            Height          =   210
            Index           =   4
            Left            =   150
            TabIndex        =   20
            Top             =   1800
            Width           =   1380
         End
         Begin VB.Label LblA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Index           =   4
            Left            =   3500
            TabIndex        =   22
            Top             =   1800
            Width           =   120
         End
         Begin VB.Label LblTitulo 
            AutoSize        =   -1  'True
            Caption         =   "Realizavel a Logo Prazo :"
            Height          =   210
            Index           =   3
            Left            =   150
            TabIndex        =   16
            Top             =   1450
            Width           =   1830
         End
         Begin VB.Label LblA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Index           =   3
            Left            =   3500
            TabIndex        =   18
            Top             =   1450
            Width           =   120
         End
         Begin VB.Label LblTitulo 
            AutoSize        =   -1  'True
            Caption         =   "&Ativo Não Circulante :"
            Height          =   210
            Index           =   1
            Left            =   150
            TabIndex        =   8
            Top             =   750
            Width           =   1560
         End
         Begin VB.Label LblA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Index           =   1
            Left            =   3500
            TabIndex        =   10
            Top             =   750
            Width           =   120
         End
         Begin VB.Label LblTitulo 
            AutoSize        =   -1  'True
            Caption         =   "&Passivo Não Circulante :"
            Height          =   210
            Index           =   6
            Left            =   150
            TabIndex        =   28
            Top             =   2500
            Width           =   1755
         End
         Begin VB.Label LblA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Index           =   6
            Left            =   3500
            TabIndex        =   30
            Top             =   2500
            Width           =   120
         End
         Begin VB.Label LblTitulo 
            AutoSize        =   -1  'True
            Caption         =   "&Ativo Circulante-Estoque :"
            Height          =   210
            Index           =   2
            Left            =   150
            TabIndex        =   12
            Top             =   1100
            Width           =   1875
         End
         Begin VB.Label LblA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Index           =   2
            Left            =   3500
            TabIndex        =   14
            Top             =   1100
            Width           =   120
         End
         Begin VB.Label LblTitulo 
            AutoSize        =   -1  'True
            Caption         =   "&Passivo Circulante :"
            Height          =   210
            Index           =   5
            Left            =   150
            TabIndex        =   24
            Top             =   2150
            Width           =   1425
         End
         Begin VB.Label LblA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Index           =   5
            Left            =   3500
            TabIndex        =   26
            Top             =   2150
            Width           =   120
         End
         Begin VB.Label LblTitulo 
            AutoSize        =   -1  'True
            Caption         =   "&Ativo Circulante :"
            Height          =   210
            Index           =   0
            Left            =   150
            TabIndex        =   4
            Top             =   400
            Width           =   1230
         End
         Begin VB.Label LblA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Index           =   0
            Left            =   3500
            TabIndex        =   6
            Top             =   400
            Width           =   120
         End
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   800
         Left            =   5730
         Picture         =   "FrmContEconomico.frx":999EB
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   5310
         Width           =   5600
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   800
         Left            =   150
         Picture         =   "FrmContEconomico.frx":99CF5
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   5310
         Width           =   5600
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
         Left            =   5790
         MaxLength       =   10
         TabIndex        =   37
         Top             =   4590
         Width           =   1200
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   60
         Top             =   6150
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowGroupTree=   -1  'True
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Próxima Pagina :"
         Height          =   210
         Left            =   3870
         TabIndex        =   36
         Top             =   4590
         Width           =   1185
      End
   End
End
Attribute VB_Name = "FrmContEconomico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Titulo As String
Dim DisoOk As Boolean
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    Me.Show: DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT * FROM ContEconFin"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtCtaMin(0) = MNull(TblCons("ContaMin00"))
    TxtCtaMax(0) = MNull(TblCons("ContaMax00"))
    TxtCtaMin(1) = MNull(TblCons("ContaMin01"))
    TxtCtaMax(1) = MNull(TblCons("ContaMax01"))
    TxtCtaMin(2) = MNull(TblCons("ContaMin02"))
    TxtCtaMax(2) = MNull(TblCons("ContaMax02"))
    TxtCtaMin(3) = MNull(TblCons("ContaMin03"))
    TxtCtaMax(3) = MNull(TblCons("ContaMax03"))
    TxtCtaMin(4) = MNull(TblCons("ContaMin04"))
    TxtCtaMax(4) = MNull(TblCons("ContaMax04"))
    TxtCtaMin(5) = MNull(TblCons("ContaMin05"))
    TxtCtaMax(5) = MNull(TblCons("ContaMax05"))
    TxtCtaMin(6) = MNull(TblCons("ContaMin06"))
    TxtCtaMax(6) = MNull(TblCons("ContaMax06"))
    TxtCtaMin(7) = MNull(TblCons("ContaMin07"))
    TxtCtaMax(7) = MNull(TblCons("ContaMax07"))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    TxtUltPagina = "1"
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CmdImpOK.SetFocus
    '****************************************************************************************************************************
    DisoOk = True
    '****************************************************************************************************************************
End Sub
Private Sub CmdImpOK_Click()
    SQL = " UPDATE ContEconFin SET" + Chr(13)
    SQL = SQL + " ContaMin00 = " + MSqlStr(TxtCtaMin(0)) + "," + Chr(13)
    SQL = SQL + " ContaMax00 = " + MSqlStr(TxtCtaMax(0)) + "," + Chr(13)
    SQL = SQL + " ContaMin01 = " + MSqlStr(TxtCtaMin(1)) + "," + Chr(13)
    SQL = SQL + " ContaMax01 = " + MSqlStr(TxtCtaMax(1)) + "," + Chr(13)
    SQL = SQL + " ContaMin02 = " + MSqlStr(TxtCtaMin(2)) + "," + Chr(13)
    SQL = SQL + " ContaMax02 = " + MSqlStr(TxtCtaMax(2)) + "," + Chr(13)
    SQL = SQL + " ContaMin03 = " + MSqlStr(TxtCtaMin(3)) + "," + Chr(13)
    SQL = SQL + " ContaMax03 = " + MSqlStr(TxtCtaMax(3)) + "," + Chr(13)
    SQL = SQL + " ContaMin04 = " + MSqlStr(TxtCtaMin(4)) + "," + Chr(13)
    SQL = SQL + " ContaMax04 = " + MSqlStr(TxtCtaMax(4)) + "," + Chr(13)
    SQL = SQL + " ContaMin05 = " + MSqlStr(TxtCtaMin(5)) + "," + Chr(13)
    SQL = SQL + " ContaMax05 = " + MSqlStr(TxtCtaMax(5)) + "," + Chr(13)
    SQL = SQL + " ContaMin06 = " + MSqlStr(TxtCtaMin(6)) + "," + Chr(13)
    SQL = SQL + " ContaMax06 = " + MSqlStr(TxtCtaMax(6)) + "," + Chr(13)
    SQL = SQL + " ContaMin07 = " + MSqlStr(TxtCtaMin(7)) + "," + Chr(13)
    SQL = SQL + " ContaMax07 = " + MSqlStr(TxtCtaMax(7)) + " " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    If TxtCtaMin(0) = "" Then TxtCtaMin(0).SetFocus: Exit Sub
    If TxtCtaMax(0) = "" Then TxtCtaMax(0).SetFocus: Exit Sub
    If TxtCtaMin(1) = "" Then TxtCtaMin(1).SetFocus: Exit Sub
    If TxtCtaMax(1) = "" Then TxtCtaMax(1).SetFocus: Exit Sub
    If TxtCtaMin(2) = "" Then TxtCtaMin(2).SetFocus: Exit Sub
    If TxtCtaMax(2) = "" Then TxtCtaMax(2).SetFocus: Exit Sub
    If TxtCtaMin(3) = "" Then TxtCtaMin(3).SetFocus: Exit Sub
    If TxtCtaMax(3) = "" Then TxtCtaMax(3).SetFocus: Exit Sub
    If TxtCtaMin(4) = "" Then TxtCtaMin(4).SetFocus: Exit Sub
    If TxtCtaMax(4) = "" Then TxtCtaMax(4).SetFocus: Exit Sub
    If TxtCtaMin(5) = "" Then TxtCtaMin(5).SetFocus: Exit Sub
    If TxtCtaMax(5) = "" Then TxtCtaMax(5).SetFocus: Exit Sub
    If TxtCtaMin(6) = "" Then TxtCtaMin(6).SetFocus: Exit Sub
    If TxtCtaMax(6) = "" Then TxtCtaMax(6).SetFocus: Exit Sub
    If TxtCtaMin(7) = "" Then TxtCtaMin(7).SetFocus: Exit Sub
    If TxtCtaMax(7) = "" Then TxtCtaMax(7).SetFocus: Exit Sub
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Me.Caption = "Criando a Tabela ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContEconomicoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContEconomicoRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2)    ," + Chr(13)
    SQL = SQL + " Valor00       NUMBER(16,4)   ," + Chr(13)
    SQL = SQL + " Valor01       NUMBER(16,4)   ," + Chr(13)
    SQL = SQL + " Valor02       NUMBER(16,4)   ," + Chr(13)
    SQL = SQL + " Valor03       NUMBER(16,4)   ," + Chr(13)
    SQL = SQL + " Valor04       NUMBER(16,4)   ," + Chr(13)
    SQL = SQL + " Valor05       NUMBER(16,4)   ," + Chr(13)
    SQL = SQL + " Valor06       NUMBER(16,4)   ," + Chr(13)
    SQL = SQL + " Valor07       NUMBER(16,4)    " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SqlTmp = "INSERT INTO " + "T" + UsuarioCodigo + "_ContEconomicoRel" + Chr(13)
    SqlTmp = SqlTmp + " ("
    SqlTmp = SqlTmp + " Empresa     ," + Chr(13)
    SqlTmp = SqlTmp + " Valor00     ," + Chr(13)
    SqlTmp = SqlTmp + " Valor01     ," + Chr(13)
    SqlTmp = SqlTmp + " Valor02     ," + Chr(13)
    SqlTmp = SqlTmp + " Valor03     ," + Chr(13)
    SqlTmp = SqlTmp + " Valor04     ," + Chr(13)
    SqlTmp = SqlTmp + " Valor05     ," + Chr(13)
    SqlTmp = SqlTmp + " Valor06     ," + Chr(13)
    SqlTmp = SqlTmp + " Valor07      " + Chr(13)
    SqlTmp = SqlTmp + " )" + Chr(13)
    SqlTmp = SqlTmp + " VALUES (" + Chr(13)
    SqlTmp = SqlTmp + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    '****************************************************************************************************************************
    Descricao = Replace(Replace(LblTitulo(0), ":", ""), "&", "")
    Me.Caption = "Analisando " + Descricao + " ...": DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT SUM(SaldoFinal) FROM ContPlanoSaldo" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(TxtCtaMin(0))) + ") >=" + MSqlStr(TxtCtaMin(0)) + Chr(13)
    SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(TxtCtaMax(0))) + ") <=" + MSqlStr(TxtCtaMax(0))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    SqlTmp = SqlTmp + MSqlNum(Abs(TblCons(0))) + " ," + Chr(13)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Descricao = Replace(Replace(LblTitulo(1), ":", ""), "&", "")
    Me.Caption = "Analisando " + Descricao + " ...": DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT SUM(SaldoFinal) FROM ContPlanoSaldo" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(TxtCtaMin(1))) + ") >=" + MSqlStr(TxtCtaMin(1)) + Chr(13)
    SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(TxtCtaMax(1))) + ") <=" + MSqlStr(TxtCtaMax(1))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    SqlTmp = SqlTmp + MSqlNum(Abs(TblCons(0))) + " ," + Chr(13)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Descricao = Replace(Replace(LblTitulo(2), ":", ""), "&", "")
    Me.Caption = "Analisando " + Descricao + " ...": DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT SUM(SaldoFinal) FROM ContPlanoSaldo" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(TxtCtaMin(2))) + ") >=" + MSqlStr(TxtCtaMin(2)) + Chr(13)
    SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(TxtCtaMax(2))) + ") <=" + MSqlStr(TxtCtaMax(2))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    SqlTmp = SqlTmp + MSqlNum(Abs(TblCons(0))) + " ," + Chr(13)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Descricao = Replace(Replace(LblTitulo(3), ":", ""), "&", "")
    Me.Caption = "Analisando " + Descricao + " ...": DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT SUM(SaldoFinal) FROM ContPlanoSaldo" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(TxtCtaMin(3))) + ") >=" + MSqlStr(TxtCtaMin(3)) + Chr(13)
    SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(TxtCtaMax(3))) + ") <=" + MSqlStr(TxtCtaMax(3))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    SqlTmp = SqlTmp + MSqlNum(Abs(TblCons(0))) + " ," + Chr(13)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Descricao = Replace(Replace(LblTitulo(4), ":", ""), "&", "")
    Me.Caption = "Analisando " + Descricao + " ...": DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT SUM(SaldoFinal) FROM ContPlanoSaldo" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(TxtCtaMin(4))) + ") >=" + MSqlStr(TxtCtaMin(4)) + Chr(13)
    SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(TxtCtaMax(4))) + ") <=" + MSqlStr(TxtCtaMax(4))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    SqlTmp = SqlTmp + MSqlNum(Abs(TblCons(0))) + " ," + Chr(13)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Descricao = Replace(Replace(LblTitulo(5), ":", ""), "&", "")
    Me.Caption = "Analisando " + Descricao + " ...": DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT SUM(SaldoFinal) FROM ContPlanoSaldo" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(TxtCtaMin(5))) + ") >=" + MSqlStr(TxtCtaMin(5)) + Chr(13)
    SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(TxtCtaMax(5))) + ") <=" + MSqlStr(TxtCtaMax(5))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    SqlTmp = SqlTmp + MSqlNum(Abs(TblCons(0))) + " ," + Chr(13)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Descricao = Replace(Replace(LblTitulo(6), ":", ""), "&", "")
    Me.Caption = "Analisando " + Descricao + " ...": DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT SUM(SaldoFinal) FROM ContPlanoSaldo" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(TxtCtaMin(6))) + ") >=" + MSqlStr(TxtCtaMin(6)) + Chr(13)
    SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(TxtCtaMax(6))) + ") <=" + MSqlStr(TxtCtaMax(6))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    SqlTmp = SqlTmp + MSqlNum(Abs(TblCons(0))) + " ," + Chr(13)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Descricao = Replace(Replace(LblTitulo(7), ":", ""), "&", "")
    Me.Caption = "Analisando " + Descricao + " ...": DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT SUM(SaldoFinal) FROM ContPlanoSaldo" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(TxtCtaMin(7))) + ") >=" + MSqlStr(TxtCtaMin(7)) + Chr(13)
    SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(TxtCtaMax(7))) + ") <=" + MSqlStr(TxtCtaMax(7))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    SqlTmp = SqlTmp + MSqlNum(Abs(TblCons(0))) + " )" + Chr(13)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    AbreTabela.SqlSELECT (SqlTmp)
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "ContEconomico.Rpt"
    Imprimir.WindowTitle = Titulo
    Screen.MousePointer = 0
    Me.Caption = Titulo
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub TxtCtaMin_GotFocus(Index As Integer)
     MensStatusBar "[F1]-Grid"
     TxtCtaMin(Index).SelStart = 0
     TxtCtaMin(Index).SelLength = Len(TxtCtaMin(Index))
     TxtCtaMin(Index).BackColor = &H80000016
End Sub
Private Sub TxtCtaMin_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCtaMin(Index) = ""
        FocoPoint = True
        Set Foco = Me.TxtCtaMin(Index)
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCtaMin_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCtaMin_LostFocus(Index As Integer)
    MensStatusBar ""
    If TxtCtaMin(Index) <> "" Then
        If Len(TxtCtaMin(Index)) <= 7 Then
            MascTip = "###########-#": MascCpo = TxtCtaMin(Index): Mascara: TxtCtaMin(Index) = Right(MascRet, 7)
            SQL = " SELECT Classificacao FROM ContPlano WHERE Redutor = " + MSqlStr(TxtCtaMin(Index))
            SQL = SQL + " AND   Empresa = " + MSqlStr("01")
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TxtCtaMin(Index) = MNull(TblCons("Classificacao"))
            End If
            Set TblCons = Nothing
        End If
        MascTip = "999999999999#": MascCpo = TxtCtaMin(Index): Mascara: TxtCtaMin(Index) = Left(Trim(MascRet) + "000000000000", 12)
        MascTip = "###########-#": MascCpo = TxtCtaMin(Index): Mascara: TxtCtaMin(Index) = MascRet
        Classificacao = Replace(TxtCtaMin(Index), "0000000000-0", "")
        Classificacao = Replace(Classificacao, "000000000-0", "")
        Classificacao = Replace(Classificacao, "0000000-0", "")
        Classificacao = Replace(Classificacao, "00000-0", "")
        TxtCtaMin(Index) = Classificacao
        DescricaoCtaMin (Index)
    End If
    TxtCtaMin(Index).BackColor = &H80000005
End Sub
Private Sub DescricaoCtaMin(Index As Integer)
    If DisoOk = False Then Exit Sub
    SQL = " SELECT Descricao FROM ContPlano WHERE Classificacao = " + MSqlStr(TxtCtaMin(Index))
    SQL = SQL + " AND   Empresa = " + MSqlStr("01")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        CtaMin = TblCons("Descricao")
        MsgBox CtaMin, , "Descrição ..."
        TxtCtaMax(Index).SelStart = 0
        TxtCtaMax(Index).SelLength = Len(TxtCtaMax(Index))
        TxtCtaMax(Index).BackColor = &H80000016
    Else
        CtaMin = "Conta Invalida ..."
        MsgBox CtaMin, , "Atenção ..."
        CtaMin = ""
        TxtCtaMin(Index) = "00000000000-0"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If CtaMin = "" Then
        TxtCtaMin(Index).ForeColor = &HC0&
    Else
        TxtCtaMin(Index).ForeColor = &H80000008
    End If
    '****************************************************************************************************************************
End Sub
'****************************************************************************************************************************
Private Sub TxtCtaMax_GotFocus(Index As Integer)
    MensStatusBar "[F1]-Grid"
    TxtCtaMax(Index).SelStart = 0
    TxtCtaMax(Index).SelLength = Len(TxtCtaMax(Index))
    TxtCtaMax(Index).BackColor = &H80000016
End Sub
Private Sub TxtCtaMax_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCtaMax(Index) = ""
        FocoPoint = True
        Set Foco = Me.TxtCtaMax(Index)
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCtaMax_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCtaMax_LostFocus(Index As Integer)
    MensStatusBar ""
    If TxtCtaMax(Index) <> "" Then
        If Len(TxtCtaMax(Index)) <= 7 Then
            MascTip = "###########-#": MascCpo = TxtCtaMax(Index): Mascara: TxtCtaMax(Index) = Right(MascRet, 7)
            SQL = " SELECT Classificacao FROM ContPlano WHERE Redutor = " + MSqlStr(TxtCtaMax(Index))
            SQL = SQL + " AND   Empresa = " + MSqlStr("01")
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TxtCtaMax(Index) = MNull(TblCons("Classificacao"))
            End If
            Set TblCons = Nothing
        End If
        MascTip = "999999999999#": MascCpo = TxtCtaMax(Index): Mascara: TxtCtaMax(Index) = Left(Trim(MascRet) + "000000000000", 12)
        MascTip = "###########-#": MascCpo = TxtCtaMax(Index): Mascara: TxtCtaMax(Index) = MascRet
        Classificacao = Replace(TxtCtaMax(Index), "0000000000-0", "")
        Classificacao = Replace(Classificacao, "000000000-0", "")
        Classificacao = Replace(Classificacao, "0000000-0", "")
        Classificacao = Replace(Classificacao, "00000-0", "")
        TxtCtaMax(Index) = Classificacao
        DescricaoCtaMax (Index)
    End If
    TxtCtaMax(Index).BackColor = &H80000005
End Sub
Private Sub DescricaoCtaMax(Index As Integer)
    If DisoOk = False Then Exit Sub
    SQL = " SELECT Descricao FROM ContPlano WHERE Classificacao = " + MSqlStr(TxtCtaMax(Index))
    SQL = SQL + " AND   Empresa = " + MSqlStr("01")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        CtaMax = TblCons("Descricao")
        MsgBox CtaMax, , "Descrição ..."
        On Error Resume Next
        TxtCtaMin(Index + 1).SelStart = 0
        TxtCtaMin(Index + 1).SelLength = Len(TxtCtaMin(Index + 1))
        TxtCtaMin(Index + 1).BackColor = &H80000016
    Else
        CtaMax = "Conta Invalida ..."
        MsgBox CtaMax, , "Atenção ..."
        CtaMax = ""
        TxtCtaMax(Index) = "00000000000-0"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If CtaMax = "" Then
        TxtCtaMax(Index).ForeColor = &HC0&
    Else
        TxtCtaMax(Index).ForeColor = &H80000008
    End If
    '****************************************************************************************************************************
End Sub
'****************************************************************************************************************************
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
'****************************************************************************************************************************
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
