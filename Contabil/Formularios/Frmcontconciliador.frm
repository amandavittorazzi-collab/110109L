VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form FrmContConciliador 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Conciliadores Contábeis"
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
   Icon            =   "FrmContConciliador.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Crystal.CrystalReport Imprimir 
      Left            =   5460
      Top             =   5580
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
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   11355
      _Version        =   65536
      _ExtentX        =   20029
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
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   900
         Left            =   6500
         Picture         =   "FrmContConciliador.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   5200
         Width           =   4000
      End
      Begin VB.CommandButton CmdOK 
         Caption         =   "&OK"
         Height          =   900
         Left            =   800
         Picture         =   "FrmContConciliador.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   5200
         Width           =   4000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   4500
         Left            =   660
         TabIndex        =   1
         Top             =   270
         Width           =   10005
         _Version        =   65536
         _ExtentX        =   17648
         _ExtentY        =   7937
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
         Begin VB.Frame Frame1 
            Height          =   1785
            Left            =   2700
            TabIndex        =   15
            Top             =   2300
            Width           =   4845
            Begin VB.TextBox TxtDataMin 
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
               ForeColor       =   &H8000000D&
               Height          =   285
               Left            =   1100
               MaxLength       =   10
               TabIndex        =   17
               Top             =   500
               Width           =   1500
            End
            Begin VB.TextBox TxtDataMax 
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
               ForeColor       =   &H8000000D&
               Height          =   285
               Left            =   2800
               MaxLength       =   10
               TabIndex        =   19
               Top             =   500
               Width           =   1500
            End
            Begin VB.TextBox TxtContaMin 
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
               ForeColor       =   &H8000000D&
               Height          =   285
               Left            =   1100
               MaxLength       =   13
               TabIndex        =   21
               Top             =   1100
               Width           =   1500
            End
            Begin VB.TextBox TxtContaMax 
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
               ForeColor       =   &H8000000D&
               Height          =   285
               Left            =   2800
               MaxLength       =   13
               TabIndex        =   23
               Top             =   1100
               Width           =   1500
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               Caption         =   "Data :"
               Height          =   195
               Left            =   300
               TabIndex        =   16
               Top             =   500
               Width           =   435
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "à"
               Height          =   195
               Left            =   2650
               TabIndex        =   18
               Top             =   500
               Width           =   90
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               Caption         =   "Conta :"
               Height          =   195
               Left            =   300
               TabIndex        =   20
               Top             =   1095
               Width           =   510
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "à"
               Height          =   195
               Left            =   2650
               TabIndex        =   22
               Top             =   1100
               Width           =   90
            End
         End
         Begin Threed.SSFrame FraRelatorio 
            Height          =   1920
            Left            =   2370
            TabIndex        =   2
            ToolTipText     =   "Duplo click para trocar nomes"
            Top             =   250
            Width           =   5505
            _Version        =   65536
            _ExtentX        =   9710
            _ExtentY        =   3387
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
            Begin Threed.SSOption OptRel 
               Height          =   255
               Index           =   2
               Left            =   120
               TabIndex        =   4
               Top             =   585
               Width           =   2500
               _Version        =   65536
               _ExtentX        =   4410
               _ExtentY        =   450
               _StockProps     =   78
               Caption         =   "OptRel"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin Threed.SSOption OptRel 
               Height          =   255
               Index           =   1
               Left            =   120
               TabIndex        =   3
               Top             =   345
               Width           =   2500
               _Version        =   65536
               _ExtentX        =   4410
               _ExtentY        =   450
               _StockProps     =   78
               Caption         =   "OptRel"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin Threed.SSOption OptRel 
               Height          =   255
               Index           =   8
               Left            =   2800
               TabIndex        =   10
               Top             =   555
               Width           =   2500
               _Version        =   65536
               _ExtentX        =   4410
               _ExtentY        =   450
               _StockProps     =   78
               Caption         =   "OptRel"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin Threed.SSOption OptRel 
               Height          =   255
               Index           =   6
               Left            =   120
               TabIndex        =   8
               Top             =   1590
               Width           =   2500
               _Version        =   65536
               _ExtentX        =   4410
               _ExtentY        =   450
               _StockProps     =   78
               Caption         =   "OptRel"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin Threed.SSOption OptRel 
               Height          =   255
               Index           =   7
               Left            =   2800
               TabIndex        =   9
               Top             =   315
               Width           =   2500
               _Version        =   65536
               _ExtentX        =   4410
               _ExtentY        =   450
               _StockProps     =   78
               Caption         =   "OptRel"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin Threed.SSOption OptRel 
               Height          =   255
               Index           =   4
               Left            =   120
               TabIndex        =   6
               Top             =   1095
               Width           =   2500
               _Version        =   65536
               _ExtentX        =   4410
               _ExtentY        =   450
               _StockProps     =   78
               Caption         =   "OptRel"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin Threed.SSOption OptRel 
               Height          =   255
               Index           =   5
               Left            =   120
               TabIndex        =   7
               Top             =   1350
               Width           =   2500
               _Version        =   65536
               _ExtentX        =   4410
               _ExtentY        =   450
               _StockProps     =   78
               Caption         =   "OptRel"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin Threed.SSOption OptRel 
               Height          =   255
               Index           =   9
               Left            =   2800
               TabIndex        =   11
               Top             =   810
               Width           =   2500
               _Version        =   65536
               _ExtentX        =   4410
               _ExtentY        =   450
               _StockProps     =   78
               Caption         =   "OptRel"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin Threed.SSOption OptRel 
               Height          =   255
               Index           =   10
               Left            =   2800
               TabIndex        =   12
               Top             =   1065
               Width           =   2500
               _Version        =   65536
               _ExtentX        =   4410
               _ExtentY        =   450
               _StockProps     =   78
               Caption         =   "OptRel"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin Threed.SSOption OptRel 
               Height          =   255
               Index           =   11
               Left            =   2800
               TabIndex        =   13
               Top             =   1305
               Width           =   2500
               _Version        =   65536
               _ExtentX        =   4410
               _ExtentY        =   450
               _StockProps     =   78
               Caption         =   "OptRel"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin Threed.SSOption OptRel 
               Height          =   255
               Index           =   12
               Left            =   2800
               TabIndex        =   14
               Top             =   1560
               Width           =   2500
               _Version        =   65536
               _ExtentX        =   4410
               _ExtentY        =   450
               _StockProps     =   78
               Caption         =   "OptRel"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin Threed.SSOption OptRel 
               Height          =   255
               Index           =   3
               Left            =   120
               TabIndex        =   5
               Top             =   840
               Width           =   2500
               _Version        =   65536
               _ExtentX        =   4410
               _ExtentY        =   450
               _StockProps     =   78
               Caption         =   "OptRel"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
         End
         Begin MSComctlLib.ProgressBar Termometro 
            Height          =   255
            Left            =   60
            TabIndex        =   26
            Top             =   4230
            Width           =   9915
            _ExtentX        =   17489
            _ExtentY        =   450
            _Version        =   393216
            Appearance      =   1
            Scrolling       =   1
         End
      End
   End
End
Attribute VB_Name = "FrmContConciliador"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim RelTitulo(12) As String
Dim RelRpt(12) As String
Dim Titulo As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Relatorios
    Me.Show
    DoEvents
    Filtrar
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
    Unload Me
End Sub
Private Sub Relatorios()
    For AA = 1 To 12
        OptRel(AA).Visible = False
    Next AA
    '****************************************************************************************************************************
    A = 0
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    If Not (ArquivExiste(Arq)) Then
        Open Arq For Output As #1
        Print #1, "Titulo                      NomedoRpt"
        Close #1
    End If
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        WW = UCase(WW)
        If Len(Trim(WW)) > 0 Then
            Nome = Trim(Left(WW, InStr(WW, "     "))): Rpt = Replace(Trim(Mid(WW, InStr(WW, "     "))), ".RPT", "")
            If (ArquivExiste(CaminhoRelatorio + Rpt + ".Rpt")) Then
                A = A + 1
                RelTitulo(A) = Nome
                RelRpt(A) = Rpt
            End If
        End If
    Wend
    Close #1
    For AA = 1 To A
        OptRel(AA).Caption = RelTitulo(AA)
        OptRel(AA).Visible = True
    Next AA
End Sub
Private Sub Filtrar()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    On Error Resume Next
    DataIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFin = MascRet
    TxtDataMin = DataIni
    TxtDataMax = DataFin
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = DataIni: Mascara: DataMinSql = MascRetSql
    MascTip = "##/##/####": MascCpo = DataFin: Mascara: DataMaxSql = MascRetSql
    On Error Resume Next
    '****************************************************************************************************************************
    SQL = " SELECT MIN(Classificacao) FROM ( " + Chr(13)
    SQL = SQL + " SELECT MIN(ContPlano.Classificacao) AS Classificacao FROM ContLancamento, ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContLancamento.Debite = ContPlano.Redutor " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Data BETWEEN " + DataMinSql + " AND " + DataMaxSql + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT MIN(ContPlano.Classificacao) AS Classificacao   FROM ContLancamento, ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContLancamento.Credite = ContPlano.Redutor " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Data BETWEEN " + DataMinSql + " AND " + DataMaxSql + Chr(13)
    SQL = SQL + " )"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtContaMin = MNull(TblCons(0))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Max(Classificacao) FROM (" + Chr(13)
    SQL = SQL + " SELECT Max(ContPlano.Classificacao) AS Classificacao FROM ContLancamento, ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContLancamento.Debite = ContPlano.Redutor " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Data BETWEEN " + DataMinSql + " AND " + DataMaxSql + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT Max(ContPlano.Classificacao) AS Classificacao  FROM  ContLancamento, ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContLancamento.Credite = ContPlano.Redutor " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Data BETWEEN " + DataMinSql + " AND " + DataMaxSql + Chr(13)
    SQL = SQL + " )"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtContaMax = MNull(TblCons(0))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub CmdOK_Click()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    DataIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MascTip = "##/##/####": MascCpo = DataIni: Mascara: DataIniSql = MascRetSql
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFinSql = MascRetSql
    '****************************************************************************************************************************
    On Error Resume Next
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".ContConciliacao"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".ContConciliacao"
    SQL = SQL + "(Sequencia     VARCHAR2(10) ," + Chr(13)
    SQL = SQL + " Data          DATE         ," + Chr(13)
    SQL = SQL + " Registro      VARCHAR2(10) ," + Chr(13)
    SQL = SQL + " CCustoD       VARCHAR2( 5) ," + Chr(13)
    SQL = SQL + " CCustoC       VARCHAR2( 5) ," + Chr(13)
    SQL = SQL + " Classificacao VARCHAR2(13) ," + Chr(13)
    SQL = SQL + " Debite        VARCHAR2( 7) ," + Chr(13)
    SQL = SQL + " Credite       VARCHAR2( 7) ," + Chr(13)
    SQL = SQL + " VrAnterior    NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " VrDebite      NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " VrCredite     NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " VrAtual       NUMBER(16,4) )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    On Error GoTo 0
    SQL = " SELECT COUNT(*) FROM ContLancamento  " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Data BETWEEN " + DataIniSql + " AND " + DataFinSql + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ( " + Chr(13)
    SQL = SQL + " Debite IN  (SELECT Redutor FROM ContPlano " + Chr(13)
    SQL = SQL + "             WHERE " + Chr(13)
    SQL = SQL + "             Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "             AND " + Chr(13)
    SQL = SQL + "             SUBSTR(REPLACE(Classificacao,'-','')||'0000000000000',1,12) BETWEEN " + AspTip + Replace(TxtContaMin, "-", "") + AspTip + " AND " + AspTip + Replace(TxtContaMax, "-", "") + AspTip
    SQL = SQL + "             ) " + Chr(13)
    SQL = SQL + " OR  " + Chr(13)
    SQL = SQL + " Credite IN (SELECT Redutor FROM ContPlano " + Chr(13)
    SQL = SQL + "            WHERE " + Chr(13)
    SQL = SQL + "            Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            SUBSTR(REPLACE(Classificacao,'-','')||'0000000000000',1,12) BETWEEN " + AspTip + Replace(TxtContaMin, "-", "") + AspTip + " AND " + AspTip + Replace(TxtContaMax, "-", "") + AspTip
    SQL = SQL + "            ) " + Chr(13)
    SQL = SQL + ")             " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = TblCons(0) + 1
    '****************************************************************************************************************************
    SQL = " SELECT * FROM ContLancamento  " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Data BETWEEN " + DataIniSql + " AND " + DataFinSql + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ( " + Chr(13)
    SQL = SQL + " Debite IN  (SELECT Redutor FROM ContPlano " + Chr(13)
    SQL = SQL + "             WHERE " + Chr(13)
    SQL = SQL + "             Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "             AND " + Chr(13)
    SQL = SQL + "             Classificacao BETWEEN " + AspTip + TxtContaMin + AspTip + " AND " + AspTip + TxtContaMax + AspTip
    SQL = SQL + "             ) " + Chr(13)
    SQL = SQL + " OR  " + Chr(13)
    SQL = SQL + " Credite IN (SELECT Redutor FROM ContPlano " + Chr(13)
    SQL = SQL + "            WHERE " + Chr(13)
    SQL = SQL + "            Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Classificacao BETWEEN " + AspTip + TxtContaMin + AspTip + " AND " + AspTip + TxtContaMax + AspTip
    SQL = SQL + "            ) " + Chr(13)
    SQL = SQL + ")             " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Sequencia = 0
        While Not (TblCons.EOF)
            Termometro.Value = Termometro.Value + 1
            If Not IsNull(TblCons("Debite")) Then
                '****************************************************************************************************************
                SQL = " SELECT Classificacao FROM ContPlano " + Chr(13)
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Redutor = " + AspTip + TblCons("Debite") + AspTip
                Set TblConsPlano = AbreTabela.SqlSELECT(SQL)
                Classificacao = TblConsPlano("Classificacao")
                Set TblConsPlano = Nothing
                '****************************************************************************************************************
                If Classificacao >= TxtContaMin And Classificacao <= TxtContaMax Then
                    SQL = "INSERT INTO " + UsuarioOracle + "." + "ContConciliacao " + Chr(13)
                    SQL = SQL + "(Sequencia  ," + Chr(13)
                    SQL = SQL + " Data       ," + Chr(13)
                    SQL = SQL + " Registro   ," + Chr(13)
                    SQL = SQL + " CCustoD    ," + Chr(13)
                    SQL = SQL + " CCustoC    ," + Chr(13)
                    SQL = SQL + " Classificacao," + Chr(13)
                    SQL = SQL + " Debite     ," + Chr(13)
                    SQL = SQL + " Credite    ," + Chr(13)
                    SQL = SQL + " VrAnterior ," + Chr(13)
                    SQL = SQL + " VrDebite   ," + Chr(13)
                    SQL = SQL + " VrCredite  ," + Chr(13)
                    SQL = SQL + " VrAtual    )" + Chr(13)
                    SQL = SQL + " VALUES (" + Chr(13)
                    '************************************************************************************************************
                    Sequencia = Sequencia + 1
                    MascTip = "#########": MascCpo = Sequencia: Mascara
                    SQL = SQL + AspTip + "1" + MascRet + AspTip + " ," + Chr(13)
                    '************************************************************************************************************
                    MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                    SQL = SQL + MascRetSql + " ," + Chr(13)
                    SQL = SQL + AspTip + TblCons("Registro") + AspTip + " ," + Chr(13)
                    SQL = SQL + AspTip + MStr(TblCons("CCustoDebite")) + AspTip + " ," + Chr(13)
                    SQL = SQL + AspTip + "99999" + AspTip + " ," + Chr(13)
                    SQL = SQL + AspTip + Classificacao + AspTip + " ," + Chr(13)
                    SQL = SQL + AspTip + TblCons("Debite") + AspTip + " ," + Chr(13)
                    SQL = SQL + AspTip + "00000-0" + AspTip + " ," + Chr(13)
                    SQL = SQL + AspTip + MStr("0") + AspTip + " ,"
                    SQL = SQL + AspTip + MStr(TblCons("Valor")) + AspTip + " ," + Chr(13)
                    SQL = SQL + AspTip + MStr("0") + AspTip + " ,"
                    SQL = SQL + AspTip + MStr("0") + AspTip + " )"
                    AbreTabela.SqlSELECT (SQL)
                End If
            End If
            If Not IsNull(TblCons("Credite")) Then
                '****************************************************************************************************************
                SQL = " SELECT Classificacao FROM ContPlano " + Chr(13)
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Redutor = " + AspTip + TblCons("Credite") + AspTip
                Set TblConsPlano = AbreTabela.SqlSELECT(SQL)
                Classificacao = TblConsPlano("Classificacao")
                Set TblConsPlano = Nothing
                '****************************************************************************************************************
                If Classificacao >= TxtContaMin And Classificacao <= TxtContaMax Then
                    SQL = "INSERT INTO " + UsuarioOracle + "." + "ContConciliacao " + Chr(13)
                    SQL = SQL + "(Sequencia  ," + Chr(13)
                    SQL = SQL + " Data       ," + Chr(13)
                    SQL = SQL + " Registro   ," + Chr(13)
                    SQL = SQL + " CCustoD    ," + Chr(13)
                    SQL = SQL + " CCustoC    ," + Chr(13)
                    SQL = SQL + " Classificacao," + Chr(13)
                    SQL = SQL + " Debite     ," + Chr(13)
                    SQL = SQL + " Credite    ," + Chr(13)
                    SQL = SQL + " VrAnterior ," + Chr(13)
                    SQL = SQL + " VrDebite   ," + Chr(13)
                    SQL = SQL + " VrCredite  ," + Chr(13)
                    SQL = SQL + " VrAtual    )" + Chr(13)
                    SQL = SQL + " VALUES (" + Chr(13)
                    '************************************************************************************************************
                    Sequencia = Sequencia + 1
                    MascTip = "#########": MascCpo = Sequencia: Mascara
                    SQL = SQL + AspTip + "1" + MascRet + AspTip + " ," + Chr(13)
                    '************************************************************************************************************
                    MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                    SQL = SQL + MascRetSql + " ," + Chr(13)
                    SQL = SQL + AspTip + TblCons("Registro") + AspTip + " ," + Chr(13)
                    SQL = SQL + AspTip + "99999" + AspTip + " ," + Chr(13)
                    SQL = SQL + AspTip + MStr(TblCons("CCustoCredite")) + AspTip + " ," + Chr(13)
                    SQL = SQL + AspTip + Classificacao + AspTip + " ," + Chr(13)
                    SQL = SQL + AspTip + "00000-0" + AspTip + " ," + Chr(13)
                    SQL = SQL + AspTip + TblCons("Credite") + AspTip + " ," + Chr(13)
                    SQL = SQL + AspTip + MStr("0") + AspTip + " ,"
                    SQL = SQL + AspTip + MStr("0") + AspTip + " ," + Chr(13)
                    SQL = SQL + AspTip + MStr(TblCons("Valor")) + AspTip + " ,"
                    SQL = SQL + AspTip + MStr("0") + AspTip + " )"
                    AbreTabela.SqlSELECT (SQL)
                End If
            End If
            TblCons.MoveNext
        Wend
    End If
    Termometro.Value = Termometro.Max
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM " + UsuarioOracle + "." + "ContConciliacao " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = TblCons(0) + 1
    '****************************************************************************************************************************
    SQL = " SELECT * FROM " + UsuarioOracle + "." + "ContConciliacao " + Chr(13)
    SQL = SQL + " ORDER BY Data, Registro"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    AC = ""
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Termometro.Value = Termometro.Value + 1
            If AC <> TblCons("Classificacao") Then
                Sequencia = 0
                SQL = "SELECT SaldoInicial FROM ContPlanoSaldo " + Chr(13)
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " MesAno = " + AspTip + Format(TxtDataMin, "MMYY") + AspTip + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Redutor = " + AspTip + Right(TblCons("Classificacao"), 7) + AspTip
                Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
                Saldo = 0: If Not (TblConsSdo.EOF) Then Saldo = TblConsSdo("SaldoInicial")
                Set TblConsSdo = Nothing
                AC = TblCons("Classificacao")
            End If
            SQL = "UPDATE  " + UsuarioOracle + "." + "ContConciliacao SET " + Chr(13)
            Sequencia = Sequencia + 1
            MascTip = "##########": MascCpo = Sequencia: Mascara
            SQL = SQL + " Sequencia = " + MSqlStr(MascRet) + "," + Chr(13)
            SQL = SQL + " VrAnterior = " + AspTip + MStr(Saldo) + AspTip + "," + Chr(13)
            Saldo = Saldo - TblCons("VrDebite")
            Saldo = Saldo + TblCons("VrCredite")
            SQL = SQL + " VrAtual = " + AspTip + MStr(Saldo) + AspTip
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Sequencia = " + AspTip + TblCons("Sequencia") + AspTip + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
        Wend
    End If
    Termometro.Value = Termometro.Max
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = TxtDataMin: Mascara: DataMin = MascRetSql
    MascTip = "##/##/####": MascCpo = TxtDataMax: Mascara: DataMax = MascRetSql
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    'CONTAS SEM MOVIMENTO
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "INSERT INTO " + UsuarioOracle + "." + "ContConciliacao " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + AspTip + "000000000" + AspTip + "," + Chr(13)
    SQL = SQL + DataMin + "," + Chr(13)
    SQL = SQL + " ContPlanoSaldo.Redutor," + Chr(13)
    SQL = SQL + AspTip + "00000" + AspTip + "," + Chr(13)
    SQL = SQL + AspTip + "99999" + AspTip + "," + Chr(13)
    SQL = SQL + " ContPlano.Classificacao," + Chr(13)
    SQL = SQL + " ContPlanoSaldo.Redutor," + Chr(13)
    SQL = SQL + AspTip + "00000-0" + AspTip + "," + Chr(13)
    SQL = SQL + " ContPlanoSaldo.SaldoInicial," + Chr(13)
    SQL = SQL + AspTip + "0" + AspTip + "," + Chr(13)
    SQL = SQL + AspTip + "0" + AspTip + "," + Chr(13)
    SQL = SQL + " ContPlanoSaldo.SaldoFinal" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContPlanoSaldo," + Chr(13)
    SQL = SQL + " ContPlano" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContPlano.Redutor = ContPlanoSaldo.Redutor" + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " ContPlanoSaldo.Empresa=" + AspTip + "01" + AspTip + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " ContPlanoSaldo.Redutor NOT IN (SELECT Debite FROM ContLancamento" + Chr(13)
    SQL = SQL + "                 WHERE " + Chr(13)
    SQL = SQL + "                 Data BETWEEN " + DataMin + " AND " + DataMax + Chr(13)
    SQL = SQL + "                 AND" + Chr(13)
    SQL = SQL + "                 Empresa=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " ContPlanoSaldo.REDUTOR NOT IN (SELECT CREDITE FROM CONTLANCAMENTO" + Chr(13)
    SQL = SQL + "                 WHERE " + Chr(13)
    SQL = SQL + "                 Data BETWEEN " + DataMin + " AND " + DataMax + Chr(13)
    SQL = SQL + "                 AND" + Chr(13)
    SQL = SQL + "                 Empresa=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " ContPlanoSaldo.MesAno = " + AspTip + Format(TxtDataMin, "MMYY") + AspTip + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " ContPlanoSaldo.SaldoFinal <> 0" + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " ContPlano.Classificacao BETWEEN " + AspTip + TxtContaMin + AspTip + " AND " + AspTip + TxtContaMax + AspTip
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE " + UsuarioOracle + "." + "ContConciliacao " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Data < " + DataMin + Chr(13)
    SQL = SQL + " OR " + Chr(13)
    SQL = SQL + " Data > " + DataMax
    AbreTabela.SqlSELECT (SQL)
    On Error Resume Next
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".ContLancamentoRel"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + "." + "ContLancamentoRel " + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT * FROM ContLancamento WHERE Registro IN (Select Registro FROM " + UsuarioOracle + "." + "ContConciliacao)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    'CONTAS SEM MOVIMENTO
    '****************************************************************************************************************************
    SQL = "INSERT INTO " + UsuarioOracle + "." + "ContLancamentoRel " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " ContPlanoSaldo.Redutor," + Chr(13)
    SQL = SQL + DataMin + "," + Chr(13)
    SQL = SQL + AspTip + "000000" + AspTip + "," + Chr(13)
    SQL = SQL + " DECODE (ContPlanoSaldo.SaldoFinal-ContPlanoSaldo.SaldoFinal ,0,ContPlanoSaldo.Redutor," + AspTip + "00000-0" + AspTip + ")," + Chr(13)
    SQL = SQL + " DECODE (ContPlanoSaldo.SaldoFinal+ContPlanoSaldo.SaldoFinal ,0,ContPlanoSaldo.Redutor," + AspTip + "00000-0" + AspTip + ")," + Chr(13)
    SQL = SQL + " NULL ," + Chr(13)
    SQL = SQL + AspTip + "SEM MOVIMENTO NO MES" + AspTip + "," + Chr(13)
    'SQL = SQL + " ABS(ContPlanoSaldo.SaldoInicial)," + Chr(13)
    SQL = SQL + AspTip + "0" + AspTip + "," + Chr(13)
    SQL = SQL + " NULL ," + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + AspTip + "99999" + AspTip + "," + Chr(13)
    SQL = SQL + AspTip + "99999" + AspTip + "," + Chr(13)
    SQL = SQL + " NULL ," + Chr(13)
    SQL = SQL + " NULL ," + Chr(13)
    SQL = SQL + " NULL " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContPlanoSaldo," + Chr(13)
    SQL = SQL + " ContPlano" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContPlano.Redutor = ContPlanoSaldo.Redutor" + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " ContPlanoSaldo.Empresa=" + AspTip + "01" + AspTip + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " ContPlanoSaldo.Redutor NOT IN (SELECT Debite FROM ContLancamento" + Chr(13)
    SQL = SQL + "                 WHERE " + Chr(13)
    SQL = SQL + "                 Data BETWEEN " + DataMin + " AND " + DataMax + Chr(13)
    SQL = SQL + "                 AND" + Chr(13)
    SQL = SQL + "                 Empresa=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " ContPlanoSaldo.REDUTOR NOT IN (SELECT CREDITE FROM CONTLANCAMENTO" + Chr(13)
    SQL = SQL + "                 WHERE " + Chr(13)
    SQL = SQL + "                 Data BETWEEN " + DataMin + " AND " + DataMax + Chr(13)
    SQL = SQL + "                 AND" + Chr(13)
    SQL = SQL + "                 Empresa=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " ContPlanoSaldo.MesAno = " + AspTip + Format(TxtDataMin, "MMYY") + AspTip + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " ContPlanoSaldo.SaldoFinal <> 0" + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " ContPlano.Classificacao BETWEEN " + AspTip + TxtContaMin + AspTip + " AND " + AspTip + TxtContaMax + AspTip
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    If DelTip = False Then
        Imprimir.Connect = ";pwd=" + SenhaMdb
        Imprimir.DataFiles(0) = CaminhoSistema + ArquivoMdb
    Else
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
    End If
    For A = 1 To 12
        If OptRel(A).Value = True Then Imprimir.ReportFileName = CaminhoRelatorio + Replace(UCase(RelRpt(A)), ".RPT", "") + ".Rpt"
    Next A
    Imprimir.WindowTitle = Me.Caption
    Imprimir.Action = 1
    Screen.MousePointer = 0
End Sub
Private Sub TxtDataMin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin.Text)
    TxtDataMin.BackColor = &H80000016
End Sub
Private Sub TxtDataMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMin_LostFocus()
    MensStatusBar ""
    If Len(TxtDataMin.Text) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMin.Text: Mascara: TxtDataMin.Text = MascRet
    End If
    TxtDataMin.BackColor = &H80000005
End Sub
Private Sub TxtDataMax_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDataMax.SelStart = 0
    TxtDataMax.SelLength = Len(TxtDataMax.Text)
    TxtDataMax.BackColor = &H80000016
End Sub
Private Sub TxtDataMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMax_LostFocus()
    MensStatusBar ""
    If Len(TxtDataMax.Text) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMax.Text: Mascara: TxtDataMax.Text = MascRet
    End If
    TxtDataMax.BackColor = &H80000005
End Sub
Private Sub TxtContaMin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtContaMin.SelStart = 0
    TxtContaMin.SelLength = Len(TxtContaMin.Text)
    TxtContaMin.BackColor = &H80000016
End Sub
Private Sub TxtContaMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtContaMin.Text = ""
        FocoPoint = True
        Set Foco = Me.TxtContaMin
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtContaMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtContaMin_LostFocus()
    MensStatusBar ""
    If Len(TxtContaMin.Text) <> 0 Then
        If Len(TxtContaMin.Text) <= 7 Then
            MascTip = "#####-#": MascCpo = Right(TxtContaMin.Text, 7): Mascara
            SQL = "SELECT Classificacao FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Redutor = " + MSqlStr(MascRet)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then TxtContaMin.Text = TblCons("Classificacao")
            Set TblCons = Nothing
        End If
        MascTip = "9############": MascCpo = TxtContaMin.Text: Mascara: TxtContaMin.Text = Left(Trim(MascRet), 11) + "-" + Right(MascRet, 1)
    End If
    TxtContaMin.BackColor = &H80000005
End Sub
Private Sub TxtContaMax_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtContaMax.SelStart = 0
    TxtContaMax.SelLength = Len(TxtContaMax.Text)
    TxtContaMax.BackColor = &H80000016
End Sub
Private Sub TxtContaMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtContaMax.Text = ""
        FocoPoint = True
        Set Foco = Me.TxtContaMax
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtContaMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtContaMax_LostFocus()
    MensStatusBar ""
    If Len(TxtContaMax.Text) <> 0 Then
        If Len(TxtContaMax.Text) <= 7 Then
            MascTip = "#####-#": MascCpo = Right(TxtContaMax.Text, 7): Mascara
            SQL = "SELECT Classificacao FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Redutor = " + MSqlStr(MascRet)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then TxtContaMax.Text = TblCons("Classificacao")
            Set TblCons = Nothing
        End If
        MascTip = "9############": MascCpo = TxtContaMax.Text: Mascara: TxtContaMax.Text = Left(Trim(MascRet), 11) + "-" + Right(MascRet, 1)
    End If
    TxtContaMax.BackColor = &H80000005
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
