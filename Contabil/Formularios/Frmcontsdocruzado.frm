VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmContSdoCruzado 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Saldos Cruzados"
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
   Icon            =   "FrmContSdoCruzado.frx":0000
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
         Picture         =   "FrmContSdoCruzado.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   5200
         Width           =   4000
      End
      Begin VB.CommandButton CmdOK 
         Caption         =   "&OK"
         Height          =   900
         Left            =   780
         Picture         =   "FrmContSdoCruzado.frx":0BD4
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
         Begin VB.PictureBox CmdTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   7470
            Picture         =   "FrmContSdoCruzado.frx":149E
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   28
            ToolTipText     =   "Selecionar Todos"
            Top             =   1980
            Width           =   300
         End
         Begin VB.PictureBox CmdNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   7800
            Picture         =   "FrmContSdoCruzado.frx":1668
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   29
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   1980
            Width           =   300
         End
         Begin VB.CheckBox ChkDemais 
            Caption         =   "Gerar todas as contas"
            Height          =   285
            Left            =   1860
            TabIndex        =   33
            Top             =   4050
            Width           =   2115
         End
         Begin VB.ListBox ListaCCusto 
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1530
            Left            =   5700
            Sorted          =   -1  'True
            TabIndex        =   27
            Top             =   390
            Width           =   4250
         End
         Begin VB.ListBox ListaCCustoSelecionado 
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1530
            Left            =   5700
            Sorted          =   -1  'True
            TabIndex        =   31
            Top             =   2520
            Width           =   4250
         End
         Begin VB.Frame Frame1 
            Height          =   1785
            Left            =   120
            TabIndex        =   15
            Top             =   2160
            Width           =   5505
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
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   1395
               MaxLength       =   10
               TabIndex        =   17
               Top             =   195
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
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   3105
               MaxLength       =   10
               TabIndex        =   19
               Top             =   195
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
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   1395
               MaxLength       =   13
               TabIndex        =   21
               Top             =   555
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
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   3105
               MaxLength       =   13
               TabIndex        =   23
               Top             =   555
               Width           =   1500
            End
            Begin Threed.SSCommand CmdFiltrar 
               Height          =   600
               Left            =   960
               TabIndex        =   32
               ToolTipText     =   "Filtrar Dados"
               Top             =   1050
               Width           =   3585
               _Version        =   65536
               _ExtentX        =   6324
               _ExtentY        =   1058
               _StockProps     =   78
               Caption         =   "Filtrar Centro de Custo"
               Outline         =   0   'False
               Picture         =   "FrmContSdoCruzado.frx":1832
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               Caption         =   "Data :"
               Height          =   195
               Left            =   250
               TabIndex        =   16
               Top             =   195
               Width           =   435
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "à"
               Height          =   195
               Left            =   2955
               TabIndex        =   18
               Top             =   195
               Width           =   90
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               Caption         =   "Classificação :"
               Height          =   195
               Left            =   250
               TabIndex        =   20
               Top             =   555
               Width           =   1020
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "à"
               Height          =   195
               Left            =   2955
               TabIndex        =   22
               Top             =   555
               Width           =   90
            End
         End
         Begin Threed.SSFrame FraRelatorio 
            Height          =   1920
            Left            =   100
            TabIndex        =   2
            ToolTipText     =   "Duplo click para trocar nomes"
            Top             =   150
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
               Value           =   -1  'True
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
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "CENTRO DE CUSTO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   5700
            TabIndex        =   26
            Top             =   210
            Width           =   4250
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   5700
            TabIndex        =   30
            Top             =   2325
            Width           =   4250
         End
      End
   End
End
Attribute VB_Name = "FrmContSdoCruzado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim RelTitulo(12) As String
Dim RelRpt(12) As String
Dim Titulo As String
Dim DataMinSql  As String
Dim DataMaxSql  As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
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
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    Filtrar
    Me.Show
    Relatorios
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
    '****************************************************************************************************************************
    SQL = " SELECT MIN(Classificacao) FROM ( " + Chr(13)
    SQL = SQL + " SELECT MIN(ContPlano.Classificacao) AS Classificacao FROM ContLancamento, ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContLancamento.Debite = ContPlano.Redutor " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContPlano.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Data BETWEEN " + DataMinSql + " AND " + DataMaxSql + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT MIN(ContPlano.Classificacao) AS Classificacao   FROM ContLancamento, ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContPlano.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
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
    SQL = SQL + " ContPlano.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Data BETWEEN " + DataMinSql + " AND " + DataMaxSql + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT Max(ContPlano.Classificacao) AS Classificacao  FROM  ContLancamento, ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContLancamento.Credite = ContPlano.Redutor " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContPlano.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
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
Private Sub CmdFiltrar_Click()
    Screen.MousePointer = vbHourglass
    '******************************************************************************************************************
    ListaCCusto.Clear
    ListaCCustoSelecionado.Clear
    '******************************************************************************************************************
    If TxtDataMin = "" Then CmdCancel.SetFocus: Exit Sub
    If TxtDataMax = "" Then CmdCancel.SetFocus: Exit Sub
    If TxtContaMin = "" Then CmdCancel.SetFocus: Exit Sub
    If TxtContaMax = "" Then CmdCancel.SetFocus: Exit Sub
    '******************************************************************************************************************
    SQL = "SELECT CCustoDebite FROM ContLancamento" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Data BETWEEN " + DataMinSql + " AND " + DataMaxSql + Chr(13)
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
    SQL = SQL + " GROUP BY CCustoDebite" + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT CCustoCredite FROM ContLancamento" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Data BETWEEN " + DataMinSql + " AND " + DataMaxSql + Chr(13)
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
    SQL = SQL + " GROUP BY CCustoCredite"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = "SELECT * FROM CadCCusto"
            SQL = SQL + " WHERE "
            SQL = SQL + " Codigo = " + AspTip + TblCons(0) + AspTip
            Set TblConsCC = AbreTabela.SqlSELECT(SQL)
            ListaCCusto.AddItem (TblConsCC("Codigo") + "-" + TblConsCC("Nome"))
            Set TblConsCC = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '******************************************************************************************************************
100
    Screen.MousePointer = 0
End Sub
Private Sub ListaCCusto_DblClick()
    Lista = ListaCCusto
    If Lista = "" Then Exit Sub
    ListaCCustoSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaCCusto.ListCount - 1
        If ListaCCusto.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaCCusto.List(A)
        End If
    Next A
    ListaCCusto.Clear
    For A = 1 To AA
        ListaCCusto.AddItem (Cpo(A))
    Next A
    ListaCCusto.SetFocus
End Sub
Private Sub ListaCCustoSelecionado_DblClick()
    Lista = ListaCCustoSelecionado
    If Lista = "" Then Exit Sub
    ListaCCusto.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaCCustoSelecionado.ListCount - 1
        If ListaCCustoSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaCCustoSelecionado.List(A)
        End If
    Next A
    ListaCCustoSelecionado.Clear
    For A = 1 To AA
        ListaCCustoSelecionado.AddItem (Cpo(A))
    Next A
    ListaCCustoSelecionado.SetFocus
End Sub
Private Sub CmdTodos_Click()
    For A = 0 To ListaCCusto.ListCount - 1
        ListaCCustoSelecionado.AddItem (ListaCCusto.List(A))
    Next A
    ListaCCusto.Clear
    ListaCCustoSelecionado.SetFocus
End Sub
Private Sub CmdNenhum_Click()
    For A = 0 To ListaCCustoSelecionado.ListCount - 1
        ListaCCusto.AddItem (ListaCCustoSelecionado.List(A))
    Next A
    ListaCCustoSelecionado.Clear
    ListaCCusto.SetFocus
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub CmdOK_Click()
    If ListaCCustoSelecionado.ListCount = 0 Then
        Msg = MsgBox("Selecione pelo menos um C.Custo", vbExclamation, "Atenção!")
        ListaCCusto.SetFocus
        Exit Sub
    End If
    For A = 1 To 12
        If OptRel(A).Visible = True And OptRel(A).Value = True Then GoTo 1000
    Next A
    Msg = MsgBox("Selecione um Relatorio", vbExclamation, "Atenção!")
    Exit Sub
1000
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DROP TABLE  " + UsuarioOracle + ".WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA    VARCHAR2(2),"
    SQL = SQL + " PERIODO    VARCHAR2(128),"
    SQL = SQL + " CONTA      VARCHAR2(128))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 1 To 99
        '************************************************************************************************************************
        SQL = "INSERT INTO " + UsuarioOracle + ".WorkEmpObs"
        SQL = SQL + " (EMPRESA,PERIODO,CONTA)"
        SQL = SQL + " VALUES ("
        SQL = SQL + AspTip + Right("00" + CStr(A), 2) + AspTip + ","
        SQL = SQL + AspTip + " PERÍODO : " + TxtDataMin + " A " + TxtDataMax + AspTip + ","
        SQL = SQL + AspTip + " CONTA : " + TxtContaMin + " A " + TxtContaMax + AspTip + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    Next A
    '****************************************************************************************************************************

    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".ContSdoCruzadoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".ContSdoCruzadoTmp" + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT Debite AS Redutor, CCustoDebite AS CCusto , SUM(Valor) AS Debito, SUM(Valor) * 0 AS Credito"
    SQL = SQL + " FROM ContLancamento  " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Data BETWEEN " + DataMinSql + " AND " + DataMaxSql + Chr(13)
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
    SQL = SQL + "GROUP BY Debite ,CCustoDebite"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + UsuarioOracle + ".ContSdoCruzadoTmp" + Chr(13)
    SQL = SQL + " SELECT Credite AS Redutor, CCustoCredite AS CCusto , SUM(Valor) * 0 AS Debito , SUM(Valor) AS Credito"
    SQL = SQL + " FROM ContLancamento  " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Data BETWEEN " + DataMinSql + " AND " + DataMaxSql + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ( " + Chr(13)
    SQL = SQL + " Credite IN  (SELECT Redutor FROM ContPlano " + Chr(13)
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
    SQL = SQL + "GROUP BY Credite ,CCustoCredite"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".ContSdoCruzadoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".ContSdoCruzadoRel" + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa , Redutor, CCusto , SUM(Debito) AS Debito , SUM(Credito) AS Credito , SUM(Credito-Debito) AS Saldo"
    SQL = SQL + " FROM " + UsuarioOracle + ".ContSdoCruzadoTmp" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " CCusto IN ("
    For A = 0 To ListaCCustoSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + AspTip + Left(ListaCCustoSelecionado.List(A), 5) + AspTip
    Next A
    SQL = SQL + " ) " + Chr(13)

    SQL = SQL + "GROUP BY  Redutor, CCusto"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".ContSdoCruzadoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE " + UsuarioOracle + ".ContSdoCruzadoRel" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Redutor NOT IN (SELECT Redutor FROM ContPlano " + Chr(13)
    SQL = SQL + "            WHERE " + Chr(13)
    SQL = SQL + "            Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            SUBSTR(REPLACE(Classificacao,'-','')||'0000000000000',1,12) BETWEEN " + AspTip + Replace(TxtContaMin, "-", "") + AspTip + " AND " + AspTip + Replace(TxtContaMax, "-", "") + AspTip
    SQL = SQL + "            ) " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If ChkDemais.Value = 1 Then
       SQL = " INSERT INTO " + UsuarioOracle + ".ContSdoCruzadoRel" + Chr(13)
       SQL = SQL + " SELECT Empresa,Redutor,"
       SQL = SQL + AspTip + "00000" + AspTip + ","
       SQL = SQL + AspTip + "0" + AspTip + ","
       SQL = SQL + AspTip + "0" + AspTip + ","
       SQL = SQL + AspTip + "0" + AspTip
       SQL = SQL + " FROM ContPlano"
       SQL = SQL + " WHERE"
       SQL = SQL + " Redutor NOT IN (SELECT Redutor FROM " + UsuarioOracle + ".ContSdoCruzadoRel)"
       SQL = SQL + " AND"
       SQL = SQL + " Elementar = " + AspTip + "E" + AspTip
       SQL = SQL + " AND"
       SQL = SQL + " SUBSTR(REPLACE(Classificacao,'-','')||'0000000000000',1,12) BETWEEN " + AspTip + Replace(TxtContaMin, "-", "") + AspTip + " AND " + AspTip + Replace(TxtContaMax, "-", "") + AspTip
       AbreTabela.SqlSELECT (SQL)
    End If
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

Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
