VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmContDemonstrativo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Demonstrativo Resultado do Exercício"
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
   Icon            =   "FrmContDemonstrativo.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Crystal.CrystalReport Imprimir 
      Left            =   11130
      Top             =   6210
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
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   60
      TabIndex        =   0
      Top             =   0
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
      Begin VB.TextBox TxtFolha 
         Alignment       =   2  'Center
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   4065
         MaxLength       =   5
         TabIndex        =   20
         Top             =   4320
         Width           =   825
      End
      Begin VB.OptionButton OptTrim 
         Caption         =   "Detalhado-Mês a Mês"
         Height          =   255
         Index           =   6
         Left            =   150
         TabIndex        =   11
         Top             =   4200
         Width           =   2000
      End
      Begin VB.OptionButton OptTrim 
         Caption         =   "Apenas do Mês"
         Height          =   255
         Index           =   5
         Left            =   150
         TabIndex        =   10
         Top             =   3795
         Width           =   2000
      End
      Begin VB.CheckBox ChkGrupo 
         Caption         =   "Não Gerar Grupo 7 com os Resultados"
         Height          =   255
         Left            =   930
         TabIndex        =   21
         Top             =   4800
         Width           =   3885
      End
      Begin VB.OptionButton OptTrim 
         Caption         =   "4.Trimestre"
         Height          =   255
         Index           =   4
         Left            =   150
         TabIndex        =   9
         Top             =   3390
         Width           =   2000
      End
      Begin VB.OptionButton OptTrim 
         Caption         =   "3.Trimestre"
         Height          =   255
         Index           =   3
         Left            =   150
         TabIndex        =   8
         Top             =   2985
         Width           =   2000
      End
      Begin VB.OptionButton OptTrim 
         Caption         =   "2.Trimestre"
         Height          =   255
         Index           =   2
         Left            =   150
         TabIndex        =   7
         Top             =   2595
         Width           =   2000
      End
      Begin VB.OptionButton OptTrim 
         Caption         =   "1.Trimestre"
         Height          =   255
         Index           =   1
         Left            =   150
         TabIndex        =   6
         Top             =   2190
         Width           =   2000
      End
      Begin VB.OptionButton OptTrim 
         Caption         =   "Anual"
         Height          =   255
         Index           =   0
         Left            =   150
         TabIndex        =   5
         Top             =   1785
         Value           =   -1  'True
         Width           =   2000
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   900
         Left            =   2670
         Picture         =   "FrmContDemonstrativo.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   5190
         Width           =   2500
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   900
         Left            =   150
         Picture         =   "FrmContDemonstrativo.frx":1194
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   5190
         Width           =   2500
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   5360
         TabIndex        =   12
         Top             =   150
         Width           =   5860
         _Version        =   65536
         _ExtentX        =   10336
         _ExtentY        =   10821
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
         Begin VB.ListBox ListaAnalise 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4935
            Left            =   120
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   16
            Top             =   510
            Width           =   5660
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   2
            Left            =   5120
            Picture         =   "FrmContDemonstrativo.frx":1A5E
            Style           =   1  'Graphical
            TabIndex        =   15
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   3
            Left            =   5450
            Picture         =   "FrmContDemonstrativo.frx":2328
            Style           =   1  'Graphical
            TabIndex        =   14
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   1
            Left            =   4790
            Picture         =   "FrmContDemonstrativo.frx":2BF2
            Style           =   1  'Graphical
            TabIndex        =   13
            ToolTipText     =   "Classificar"
            Top             =   135
            Width           =   320
         End
         Begin VB.Label LblDisp 
            Alignment       =   2  'Center
            BackColor       =   &H00E3FDFB&
            BorderStyle     =   1  'Fixed Single
            Height          =   255
            Left            =   120
            TabIndex        =   18
            Top             =   5760
            Width           =   5615
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "CENTRO DE CUSTOS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   3
            Left            =   120
            TabIndex        =   17
            Top             =   150
            Width           =   4655
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   5490
            Picture         =   "FrmContDemonstrativo.frx":34BC
            Stretch         =   -1  'True
            Top             =   5430
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   5280
            Picture         =   "FrmContDemonstrativo.frx":3D86
            Stretch         =   -1  'True
            Top             =   5430
            Visible         =   0   'False
            Width           =   270
         End
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Próxima Folha :"
         Height          =   210
         Left            =   2580
         TabIndex        =   19
         Top             =   4380
         Width           =   1095
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Caption         =   "Demonstrativo Resultado do Exercício"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   1530
         TabIndex        =   4
         Top             =   1000
         Width           =   1920
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   2565
         Left            =   2190
         Picture         =   "FrmContDemonstrativo.frx":4650
         Stretch         =   -1  'True
         Top             =   1700
         Width           =   2805
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "DRE"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   36
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   840
         Left            =   1695
         TabIndex        =   3
         Top             =   240
         Width           =   1545
      End
   End
End
Attribute VB_Name = "FrmContDemonstrativo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    Me.Show
    '****************************************************************************************************************************
    TxtFolha = "2"
    '****************************************************************************************************************************
    CarregaCCusto
    '****************************************************************************************************************************
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub CmdImpOK_Click()
    Screen.MousePointer = vbHourglass
    Demonstrativo
    Screen.MousePointer = 0
End Sub
'********************************************************************************************************************************
'************************************************* CCUSTO ***********************************************************************
'********************************************************************************************************************************
Private Sub CarregaCCusto()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaAnalise.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadCCusto  " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT CCusto" + Chr(13)
    SQL = SQL + "            FROM ContPlanoSaldoCC" + Chr(13)
    SQL = SQL + "            WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "            GROUP BY CCusto " + Chr(13)
    SQL = SQL + "            )" + Chr(13)
    SQL = SQL + " ORDER BY Nome,Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaAnalise.AddItem MLeftSt(TblCons("Nome") + " " + Chr(133) + " " + TblCons("Codigo"), 100) + TblCons("Codigo")
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    ListaAnalise.Visible = False
    For A = 0 To ListaAnalise.ListCount - 1
        ListaAnalise.Selected(A) = True
    Next A
    ListaAnalise.ListIndex = -1
    ListaAnalise.TopIndex = 0
    ListaAnalise.Visible = True
    DoEvents
    Screen.MousePointer = 0
End Sub
Private Sub CmdLista_Click(Index As Integer)
    If Index = 1 Then
       ListaAnalise.Visible = False
       For A = 0 To ListaAnalise.ListCount - 1
           Cod = Mid(ListaAnalise.List(A), 101)
           Pri = Trim(MLeft(ListaAnalise.List(A), " " + Chr(133) + " "))
           Sec = Trim(MRight(Left(ListaAnalise.List(A), 100), " " + Chr(133) + " "))
           ListaAnalise.List(A) = MLeftSt(Sec + " " + Chr(133) + " " + Pri, 100) + Cod
       Next A
       ListaAnalise.Visible = True
       DoEvents
       Exit Sub
    End If
    If Index = 2 Then
        ListaAnalise.Visible = False
        DoEvents
        If InStr(UCase(CmdLista(2).ToolTipText), UCase("Todos")) <> 0 Then
            CmdLista(2).ToolTipText = ""
            For A = 0 To ListaAnalise.ListCount - 1
                ListaAnalise.Selected(A) = True
            Next A
            CmdLista(1).ToolTipText = ""
            ListaAnalise.ListIndex = -1
            CmdLista(2).ToolTipText = "Limpar"
            CmdLista(2).Picture = ImgLista(1).Picture
            CmdLista(3).Enabled = True
        Else
            CmdLista(2).ToolTipText = ""
            For A = 0 To ListaAnalise.ListCount - 1
                ListaAnalise.Selected(A) = False
            Next A
            CmdLista(1).ToolTipText = ""
            ListaAnalise.ListIndex = -1
            CmdLista(2).Picture = ImgLista(0).Picture
            CmdLista(2).ToolTipText = "Todos"
            CmdLista(3).Enabled = False
            CmdImpOk.Enabled = False
        End If
        ListaAnalise.Visible = True
        DoEvents
        Exit Sub
    End If
    If Index = 3 Then
        LblDisp = ""
        CmdImpOk.Enabled = True
        CmdImpOk.SetFocus
    End If
End Sub
Private Sub ListaAnalise_Click()
    LblDisp = Trim(Left(ListaAnalise.List(ListaAnalise.ListIndex), 100))
    If CmdLista(2).ToolTipText = "" Then Exit Sub
End Sub
Private Sub ListaAnalise_ItemCheck(Item As Integer)
    If CmdLista(2).ToolTipText = "" Then Exit Sub
    If PLstCount(ListaAnalise) <> 0 Then
        CmdLista(2).ToolTipText = ""
        CmdLista(1).ToolTipText = ""
        ListaAnalise.ListIndex = -1
        CmdLista(2).ToolTipText = "Limpar"
        CmdLista(2).Picture = ImgLista(1).Picture
        CmdLista(3).Enabled = True
    Else
        CmdLista(2).ToolTipText = ""
        CmdLista(1).ToolTipText = ""
        ListaAnalise.ListIndex = -1
        CmdLista(2).Picture = ImgLista(0).Picture
        CmdLista(2).ToolTipText = "Todos"
        CmdLista(3).Enabled = False
        CmdImpOk.Enabled = False
    End If
End Sub
Private Sub Demonstrativo()
    Dim Dats                                                                        As String
    Dim DatMes                                                                      As String
    Dim DatMesMes                                                                   As String
    Dim MesMes                                                                      As Integer
    '*****************************************************************************************************************************
    Titulo = Me.Caption
    '*****************************************************************************************************************************
    If OptTrim(0).Value = True Then Dats = "'01XX','02XX','03XX','04XX','05XX','06XX','07XX','08XX','09XX','10XX','11XX','12XX'"
    If OptTrim(1).Value = True Then Dats = "'01XX','02XX','03XX'"
    If OptTrim(2).Value = True Then Dats = "'04XX','05XX','06XX'"
    If OptTrim(3).Value = True Then Dats = "'07XX','08XX','09XX'"
    If OptTrim(4).Value = True Then Dats = "'10XX','11XX','12XX'"
    If OptTrim(5).Value = True Then Dats = MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    If OptTrim(6).Value = True Then Dats = "'01XX','02XX','03XX','04XX','05XX','06XX','07XX','08XX','09XX','10XX','11XX','12XX'"
    '*****************************************************************************************************************************
    DatMes = Replace(Dats, "XX", "/" + Format(TblWorkEmp("Data"), "YYYY"))
    Dats = Replace(Dats, "XX", Format(TblWorkEmp("Data"), "YY"))
    '*****************************************************************************************************************************
    LblDisp = ""
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    Me.Caption = "Zerando a Tabela ...": DoEvents
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoRel AS" + Chr(13)
    SQL = SQL + " SELECT * FROM ContPlano WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " DataBase      DATE          ," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(200)," + Chr(13)
    SQL = SQL + " CCusto        VARCHAR2(2048)," + Chr(13)
    SQL = SQL + " Livro         NUMBER(3) ,"
    SQL = SQL + " Folha         NUMBER(4)"
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " (Empresa,DataBase,Filtro,CCusto,Livro,Folha)" + Chr(13)
    SQL = SQL + " VALUES ("
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + " " + MSqlDat(TxtData) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr("MESES:" + Replace(DatMes, "                                                                                            '", "")) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr(Left("CCUSTO:" + PLstSel("T", ListaAnalise, 5, "R", True, "CCusto"), 2048)) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr(TxtLivro) + "," + MSqlStr(MFormat(Val(TxtFolha) - 1, "####")) + ")"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = "Selecionando Lançamentos ...": DoEvents
    '*****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel " + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Redutor, " + Chr(13)
    SQL = SQL + " Empresa, " + Chr(13)
    If OptTrim(6).Value = True Then
        SQL = SQL + " MesAno, " + Chr(13)
    End If
    SQL = SQL + " 0 AS SaldoInicial, " + Chr(13)
    SQL = SQL + " SUM(Debito) AS Debito, " + Chr(13)
    SQL = SQL + " SUM(Credito) AS Credito, " + Chr(13)
    SQL = SQL + " 0 AS SaldoFinal, " + Chr(13)
    SQL = SQL + " Classificacao, " + Chr(13)
    SQL = SQL + " Elementar  " + Chr(13)
    SQL = SQL + " FROM ContPlanoSaldoCC " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno IN (" + Dats + ")" + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("E") + Chr(13)
    SQL = SQL + " AND   Classificacao >= " + MSqlStr("3") + Chr(13)
    SQL = SQL + PLstSel("A", ListaAnalise, 5, "R", True, "CCusto") + Chr(13)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " Redutor, " + Chr(13)
    SQL = SQL + " Empresa, " + Chr(13)
    If OptTrim(6).Value = True Then
        SQL = SQL + " MesAno, " + Chr(13)
    End If
    SQL = SQL + " Classificacao, " + Chr(13)
    SQL = SQL + " Elementar  "
    AbreTabela.SqlSELECT (SQL)
    If OptTrim(6).Value = False Then
        '*************************************************************************************************************************
        Me.Caption = "Excluindo Lançamentos Lote 999999 ...": DoEvents
        '*************************************************************************************************************************
        SQL = " SELECT Debite,Credite,SUM(Valor) AS Valor " + Chr(13)
        SQL = SQL + " FROM  (" + Chr(13)
        SQL = SQL + "                 SELECT L.Debite,'XXXXX-X' AS Credite,C.Valor" + Chr(13)
        SQL = SQL + "                 FROM  ContLancamento L,ContLancamentoCCusto C" + Chr(13)
        SQL = SQL + "                 WHERE L.Registro = C.Registro" + Chr(13)
        SQL = SQL + "                 AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   TO_CHAR(L.Data,'MMRR') IN (" + Dats + ")" + Chr(13)
        SQL = SQL + "                 AND   L.Lote = " + MSqlStr("999999") + Chr(13)
        SQL = SQL + "                 AND   C.DC = 'D'" + Chr(13)
        SQL = SQL + "                " + PLstSel("A", ListaAnalise, 5, "R", True, "C.CCusto") + Chr(13)
        SQL = SQL + "                 UNION ALL" + Chr(13)
        SQL = SQL + "                 SELECT 'XXXXX-X' AS Debite,L.Credite,C.Valor" + Chr(13)
        SQL = SQL + "                 FROM  ContLancamento L,ContLancamentoCCusto C" + Chr(13)
        SQL = SQL + "                 WHERE L.Registro = C.Registro" + Chr(13)
        SQL = SQL + "                 AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   TO_CHAR(L.Data,'MMRR') IN (" + Dats + ")" + Chr(13)
        SQL = SQL + "                 AND   L.Lote = " + MSqlStr("999999") + Chr(13)
        SQL = SQL + "                 AND   C.DC = 'C'" + Chr(13)
        SQL = SQL + "                " + PLstSel("A", ListaAnalise, 5, "R", True, "C.CCusto") + Chr(13)
        SQL = SQL + "       ) A" + Chr(13)
        SQL = SQL + " GROUP BY Debite,Credite"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Debite = TblCons("Debite")
                Credite = TblCons("Credite")
                Valor = TblCons("Valor")
                '*****************************************************************************************************************
                If Debite <> "XXXXX-X" Then
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET " + Chr(13)
                    SQL = SQL + " Debito = Debito - " + MSqlNum(Valor) + "," + Chr(13)
                    SQL = SQL + " SaldoFinal = SaldoFinal - " + MSqlNum(Valor) + Chr(13)
                    SQL = SQL + " WHERE Redutor = " + MSqlStr(Debite)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '*****************************************************************************************************************
                If Credite <> "XXXXX-X" Then
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET " + Chr(13)
                    SQL = SQL + " Credito = Credito - " + MSqlNum(Valor) + "," + Chr(13)
                    SQL = SQL + " SaldoFinal = SaldoFinal + " + MSqlNum(Valor) + Chr(13)
                    SQL = SQL + " WHERE Redutor = " + MSqlStr(Credite)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '*****************************************************************************************************************
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    Else
        For MesMes = 1 To 12
            '*********************************************************************************************************************
            DatMesMes = PFormat(MesMes, "##") + Format(TblWorkEmp("Data"), "YY")
            '*********************************************************************************************************************
            Me.Caption = "Excluindo Lançamentos Lote 999999 - Mês : " + DatMesMes + " ...": DoEvents
            '*********************************************************************************************************************
            SQL = " SELECT Debite,Credite,SUM(Valor) AS Valor " + Chr(13)
            SQL = SQL + " FROM  (" + Chr(13)
            SQL = SQL + "                 SELECT L.Debite,'XXXXX-X' AS Credite,C.Valor" + Chr(13)
            SQL = SQL + "                 FROM  ContLancamento L,ContLancamentoCCusto C" + Chr(13)
            SQL = SQL + "                 WHERE L.Registro = C.Registro" + Chr(13)
            SQL = SQL + "                 AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "                 AND   TO_CHAR(L.Data,'MMRR') IN (" + MSqlStr(DatMesMes) + ")" + Chr(13)
            SQL = SQL + "                 AND   L.Lote = " + MSqlStr("999999") + Chr(13)
            SQL = SQL + "                 AND   C.DC = 'D'" + Chr(13)
            SQL = SQL + "                " + PLstSel("A", ListaAnalise, 5, "R", True, "C.CCusto") + Chr(13)
            SQL = SQL + "                 UNION ALL" + Chr(13)
            SQL = SQL + "                 SELECT 'XXXXX-X' AS Debite,L.Credite,C.Valor" + Chr(13)
            SQL = SQL + "                 FROM  ContLancamento L,ContLancamentoCCusto C" + Chr(13)
            SQL = SQL + "                 WHERE L.Registro = C.Registro" + Chr(13)
            SQL = SQL + "                 AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "                 AND   TO_CHAR(L.Data,'MMRR') IN (" + MSqlStr(DatMesMes) + ")" + Chr(13)
            SQL = SQL + "                 AND   L.Lote = " + MSqlStr("999999") + Chr(13)
            SQL = SQL + "                 AND   C.DC = 'C'" + Chr(13)
            SQL = SQL + "                " + PLstSel("A", ListaAnalise, 5, "R", True, "C.CCusto") + Chr(13)
            SQL = SQL + "       ) A" + Chr(13)
            SQL = SQL + " GROUP BY Debite,Credite"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    Debite = TblCons("Debite")
                    Credite = TblCons("Credite")
                    Valor = TblCons("Valor")
                    '*************************************************************************************************************
                    If Debite <> "XXXXX-X" Then
                        SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET " + Chr(13)
                        SQL = SQL + " Debito = Debito - " + MSqlNum(Valor) + "," + Chr(13)
                        SQL = SQL + " SaldoFinal = SaldoFinal - " + MSqlNum(Valor) + Chr(13)
                        SQL = SQL + " WHERE Redutor = " + MSqlStr(Debite) + Chr(13)
                        SQL = SQL + " AND   MesAno = " + MSqlStr(DatMesMes)
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    '*************************************************************************************************************
                    If Credite <> "XXXXX-X" Then
                        SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET " + Chr(13)
                        SQL = SQL + " Credito = Credito - " + MSqlNum(Valor) + "," + Chr(13)
                        SQL = SQL + " SaldoFinal = SaldoFinal + " + MSqlNum(Valor) + Chr(13)
                        SQL = SQL + " WHERE Redutor = " + MSqlStr(Credite) + Chr(13)
                        SQL = SQL + " AND   MesAno = " + MSqlStr(DatMesMes)
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    '*************************************************************************************************************
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '*********************************************************************************************************************
        Next MesMes
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    Me.Caption = "Analisando Contas Sem Movimento ...": DoEvents
    '*****************************************************************************************************************************
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + " WHERE SaldoInicial = 0 " + Chr(13)
    SQL = SQL + " AND   Debito = 0 " + Chr(13)
    SQL = SQL + " AND   Credito = 0 " + Chr(13)
    SQL = SQL + " AND   SaldoFinal = 0 " + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("E") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    If OptTrim(6).Value = False Then
        '*************************************************************************************************************************
        Me.Caption = "Preparando Contas Basicas ...": DoEvents
        '*************************************************************************************************************************
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel (" + Chr(13)
        SQL = SQL + " Redutor ," + Chr(13)
        SQL = SQL + " Classificacao ," + Chr(13)
        SQL = SQL + " Elementar ," + Chr(13)
        SQL = SQL + " Empresa ," + Chr(13)
        SQL = SQL + " SaldoInicial," + Chr(13)
        SQL = SQL + " Debito ," + Chr(13)
        SQL = SQL + " Credito," + Chr(13)
        SQL = SQL + " SaldoFinal )" + Chr(13)
        SQL = SQL + " (" + Chr(13)
        SQL = SQL + " SELECT Redutor ,Classificacao,Elementar,Empresa , 0, 0, 0, 0" + Chr(13)
        SQL = SQL + " FROM ContPlano " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Elementar = " + MSqlStr("B") + Chr(13)
        SQL = SQL + " AND   Classificacao IN(" + Chr(13)
        SQL = SQL + "                        SELECT SUBSTR(Classificacao,1,1)" + Chr(13)
        SQL = SQL + "                        FROM " + Chr(13)
        SQL = SQL + "                        " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
        SQL = SQL + "                        GROUP BY SUBSTR(Classificacao,1,1)" + Chr(13)
        SQL = SQL + "                        UNION" + Chr(13)
        SQL = SQL + "                        SELECT SUBSTR(Classificacao,1,2)" + Chr(13)
        SQL = SQL + "                        FROM" + Chr(13)
        SQL = SQL + "                        " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
        SQL = SQL + "                        GROUP BY SUBSTR(Classificacao,1,2)" + Chr(13)
        SQL = SQL + "                        UNION" + Chr(13)
        SQL = SQL + "                        SELECT SUBSTR(Classificacao,1,4)" + Chr(13)
        SQL = SQL + "                        FROM" + Chr(13)
        SQL = SQL + "                        " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
        SQL = SQL + "                        GROUP BY SUBSTR(Classificacao,1,4)" + Chr(13)
        SQL = SQL + "                        UNION" + Chr(13)
        SQL = SQL + "                        SELECT SUBSTR(Classificacao,1,6)" + Chr(13)
        SQL = SQL + "                        FROM" + Chr(13)
        SQL = SQL + "                        " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
        SQL = SQL + "                        GROUP BY SUBSTR(Classificacao,1,6)" + Chr(13)
        SQL = SQL + "                        )" + Chr(13)
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    Else
        For MesMes = 1 To 12
            '*********************************************************************************************************************
            DatMesMes = PFormat(MesMes, "##") + Format(TblWorkEmp("Data"), "YY")
            '*********************************************************************************************************************
            Me.Caption = "Preparando Contas Basicas - Mês : " + DatMesMes + " ...": DoEvents
            '*********************************************************************************************************************
            SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel (" + Chr(13)
            SQL = SQL + " Redutor ," + Chr(13)
            SQL = SQL + " Classificacao ," + Chr(13)
            SQL = SQL + " Elementar ," + Chr(13)
            SQL = SQL + " Empresa ," + Chr(13)
            SQL = SQL + " MesAno, " + Chr(13)
            SQL = SQL + " SaldoInicial," + Chr(13)
            SQL = SQL + " Debito ," + Chr(13)
            SQL = SQL + " Credito," + Chr(13)
            SQL = SQL + " SaldoFinal )" + Chr(13)
            SQL = SQL + " (" + Chr(13)
            SQL = SQL + " SELECT Redutor ,Classificacao,Elementar,Empresa," + MSqlStr(DatMesMes) + " , 0, 0, 0, 0" + Chr(13)
            SQL = SQL + " FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Elementar = " + MSqlStr("B") + Chr(13)
            SQL = SQL + " AND   Classificacao IN(" + Chr(13)
            SQL = SQL + "                        SELECT SUBSTR(Classificacao,1,1)" + Chr(13)
            SQL = SQL + "                        FROM " + Chr(13)
            SQL = SQL + "                        " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
            SQL = SQL + "                        GROUP BY SUBSTR(Classificacao,1,1)" + Chr(13)
            SQL = SQL + "                        UNION" + Chr(13)
            SQL = SQL + "                        SELECT SUBSTR(Classificacao,1,2)" + Chr(13)
            SQL = SQL + "                        FROM" + Chr(13)
            SQL = SQL + "                        " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
            SQL = SQL + "                        GROUP BY SUBSTR(Classificacao,1,2)" + Chr(13)
            SQL = SQL + "                        UNION" + Chr(13)
            SQL = SQL + "                        SELECT SUBSTR(Classificacao,1,4)" + Chr(13)
            SQL = SQL + "                        FROM" + Chr(13)
            SQL = SQL + "                        " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
            SQL = SQL + "                        GROUP BY SUBSTR(Classificacao,1,4)" + Chr(13)
            SQL = SQL + "                        UNION" + Chr(13)
            SQL = SQL + "                        SELECT SUBSTR(Classificacao,1,6)" + Chr(13)
            SQL = SQL + "                        FROM" + Chr(13)
            SQL = SQL + "                        " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
            SQL = SQL + "                        GROUP BY SUBSTR(Classificacao,1,6)" + Chr(13)
            SQL = SQL + "                        )" + Chr(13)
            SQL = SQL + " )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
        Next MesMes
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel " + Chr(13)
    SQL = SQL + " WHERE Redutor = " + MSqlStr("00000-0")
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET" + Chr(13)
    SQL = SQL + " Elementar = " + MSqlStr("E") + Chr(13)
    SQL = SQL + " WHERE Elementar IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    If OptTrim(6).Value = False Then
        '*************************************************************************************************************************
        Me.Caption = "Totalizando Contas Basicas ...": DoEvents
        '*************************************************************************************************************************
        SQL = "SELECT Classificacao FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel " + Chr(13)
        SQL = SQL + " WHERE Elementar = " + MSqlStr("B")
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Classif = Trim(TblCons("Classificacao"))
                SQL = "SELECT  SUM(SaldoInicial),SUM(Debito),SUM(Credito),SUM(SaldoFinal) FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel " + Chr(13)
                SQL = SQL + " WHERE Elementar = " + MSqlStr("E") + Chr(13)
                SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(Classif)) + ") = " + MSqlStr(Classif)
                Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsTot.EOF) Then
                    SaldoInicial = 0: If Not (IsNull(TblConsTot(0))) Then SaldoInicial = TblConsTot(0)
                    Debito = 0: If Not (IsNull(TblConsTot(1))) Then Debito = TblConsTot(1)
                    Credito = 0: If Not (IsNull(TblConsTot(2))) Then Credito = TblConsTot(2)
                    SaldoFinal = 0: If Not (IsNull(TblConsTot(3))) Then SaldoFinal = TblConsTot(3)
                    '*************************************************************************************************************
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET " + Chr(13)
                    SQL = SQL + " SaldoInicial = " + AspTip + MStr(SaldoInicial) + AspTip + "," + Chr(13)
                    SQL = SQL + " Debito = " + MSqlNum(Debito) + "," + Chr(13)
                    SQL = SQL + " Credito = " + MSqlNum(Credito) + "," + Chr(13)
                    SQL = SQL + " SaldoFinal = " + MSqlNum(SaldoFinal) + Chr(13)
                    SQL = SQL + " WHERE Classificacao = " + MSqlStr(Classif)
                    AbreTabela.SqlSELECT (SQL)
                End If
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '*************************************************************************************************************************
        SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET " + Chr(13)
        SQL = SQL + " SaldoFinal = SaldoInicial - Debito + Credito "
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " SELECT SUM(SaldoFinal) FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
        SQL = SQL + " WHERE Elementar = 'E'" + Chr(13)
        SQL = SQL + " AND   SUBSTR(Classificacao,1,1) " + MSqlStrBt("3", "6") + Chr(13)   ' AQUIO
        Set TblConsLp = AbreTabela.SqlSELECT(SQL)
        '*************************************************************************************************************************
        LucroPrejuizo = MVal(TblConsLp(0))
        '*************************************************************************************************************************
        Set TblConsLp = Nothing
        If ChkGrupo.Value = 0 Then
            '*********************************************************************************************************************
            SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel (Empresa,Redutor,Classificacao,SaldoFinal)" + Chr(13)
            SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ",'99999-0','7'," + MSqlNum(LucroPrejuizo) + " FROM DUAL"
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel (Empresa,Redutor,Classificacao,SaldoFinal)" + Chr(13)
            SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ",'99999-1','71'," + MSqlNum(LucroPrejuizo) + " FROM DUAL"
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel (Empresa,Redutor,Classificacao,SaldoFinal)" + Chr(13)
            SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ",'99999-2','7101'," + MSqlNum(LucroPrejuizo) + " FROM DUAL"
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel (Empresa,Redutor,Classificacao,SaldoFinal)" + Chr(13)
            SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ",'99999-3','710101'," + MSqlNum(LucroPrejuizo) + " FROM DUAL"
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel (Empresa,Redutor,Classificacao,SaldoFinal)" + Chr(13)
            SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ",'99999-4','71010199999-4'," + MSqlNum(LucroPrejuizo) + " FROM DUAL"
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoRel (Empresa,Redutor,Classificacao,Descricao,Elementar,Grupo,GrupoGeral)" + Chr(13)
            SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ",'99999-0','7','RESULTADO','B','7','7' FROM DUAL"
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoRel (Empresa,Redutor,Classificacao,Descricao,Elementar,Grupo,GrupoGeral)" + Chr(13)
            SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ",'99999-1','71','RESULTADO DO EXERCICIO','B','71','7' FROM DUAL"
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoRel (Empresa,Redutor,Classificacao,Descricao,Elementar,Grupo,GrupoGeral)" + Chr(13)
            SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ",'99999-2','7101','LUCRO OU PREJUIZO','B','7101','7' FROM DUAL"
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoRel (Empresa,Redutor,Classificacao,Descricao,Elementar,Grupo,GrupoGeral)" + Chr(13)
            SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ",'99999-3','710101','LUCRO OU PREJUIZO DO EXERCICIO','B','710101','7' FROM DUAL"
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            If LucroPrejuizo > 0 Then
                SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoRel (Empresa,Redutor,Classificacao,Descricao,Elementar,Grupo,GrupoGeral)" + Chr(13)
                SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ",'99999-4','71010199999-4','LUCRO DO EXERCICIO','E','710101','7' FROM DUAL"
                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoRel (Empresa,Redutor,Classificacao,Descricao,Elementar,Grupo,GrupoGeral)" + Chr(13)
                SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ",'99999-4','71010199999-4','PREJUIZO DO EXERCICIO','E','710101','7' FROM DUAL"
                AbreTabela.SqlSELECT (SQL)
            End If
            '*********************************************************************************************************************
        End If
    Else
        '*************************************************************************************************************************
        For MesMes = 1 To 12
            '*********************************************************************************************************************
            DatMesMes = PFormat(MesMes, "##") + Format(TblWorkEmp("Data"), "YY")
            '*********************************************************************************************************************
            Me.Caption = "Totalizando Contas Basicas ... Mes Ano : " + DatMesMes: DoEvents
            '*********************************************************************************************************************
            SQL = "SELECT Classificacao FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel " + Chr(13)
            SQL = SQL + " WHERE Elementar = " + MSqlStr("B") + Chr(13)
            SQL = SQL + " AND   MesAno = " + MSqlStr(DatMesMes)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    Classif = Trim(TblCons("Classificacao"))
                    SQL = "SELECT  SUM(SaldoInicial),SUM(Debito),SUM(Credito),SUM(SaldoFinal) FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel " + Chr(13)
                    SQL = SQL + " WHERE Elementar = " + MSqlStr("E") + Chr(13)
                    SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(Classif)) + ") = " + MSqlStr(Classif) + Chr(13)
                    SQL = SQL + " AND   MesAno = " + MSqlStr(DatMesMes)
                    Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsTot.EOF) Then
                        SaldoInicial = 0: If Not (IsNull(TblConsTot(0))) Then SaldoInicial = TblConsTot(0)
                        Debito = 0: If Not (IsNull(TblConsTot(1))) Then Debito = TblConsTot(1)
                        Credito = 0: If Not (IsNull(TblConsTot(2))) Then Credito = TblConsTot(2)
                        SaldoFinal = 0: If Not (IsNull(TblConsTot(3))) Then SaldoFinal = TblConsTot(3)
                        '*********************************************************************************************************
                        SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET " + Chr(13)
                        SQL = SQL + " SaldoInicial = " + AspTip + MStr(SaldoInicial) + AspTip + "," + Chr(13)
                        SQL = SQL + " Debito = " + MSqlNum(Debito) + "," + Chr(13)
                        SQL = SQL + " Credito = " + MSqlNum(Credito) + "," + Chr(13)
                        SQL = SQL + " SaldoFinal = " + MSqlNum(SaldoFinal) + Chr(13)
                        SQL = SQL + " WHERE Classificacao = " + MSqlStr(Classif) + Chr(13)
                        SQL = SQL + " AND   MesAno = " + MSqlStr(DatMesMes)
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '*********************************************************************************************************************
            SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET " + Chr(13)
            SQL = SQL + " SaldoFinal = SaldoInicial - Debito + Credito " + Chr(13)
            SQL = SQL + " WHERE   MesAno = " + MSqlStr(DatMesMes)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = " SELECT SUM(SaldoFinal) FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel WHERE Elementar = 'E'" + Chr(13)
            SQL = SQL + " AND   MesAno = " + MSqlStr(DatMesMes)
            Set TblConsLp = AbreTabela.SqlSELECT(SQL)
            LucroPrejuizo = MVal(TblConsLp(0))
            Set TblConsLp = Nothing
            If ChkGrupo.Value = 0 Then
                '*****************************************************************************************************************
                SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel (Empresa,MesAno,Redutor,Classificacao,SaldoFinal)" + Chr(13)
                SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + "," + MSqlStr(DatMesMes) + ",'99999-0','7'," + MSqlNum(LucroPrejuizo) + " FROM DUAL"
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel (Empresa,MesAno,Redutor,Classificacao,SaldoFinal)" + Chr(13)
                SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + "," + MSqlStr(DatMesMes) + ",'99999-1','71'," + MSqlNum(LucroPrejuizo) + " FROM DUAL"
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel (Empresa,MesAno,Redutor,Classificacao,SaldoFinal)" + Chr(13)
                SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + "," + MSqlStr(DatMesMes) + ",'99999-2','7101'," + MSqlNum(LucroPrejuizo) + " FROM DUAL"
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel (Empresa,MesAno,Redutor,Classificacao,SaldoFinal)" + Chr(13)
                SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + "," + MSqlStr(DatMesMes) + ",'99999-3','710101'," + MSqlNum(LucroPrejuizo) + " FROM DUAL"
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel (Empresa,MesAno,Redutor,Classificacao,SaldoFinal)" + Chr(13)
                SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + "," + MSqlStr(DatMesMes) + ",'99999-4','71010199999-4'," + MSqlNum(LucroPrejuizo) + " FROM DUAL"
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                If MesMes = 1 Then
                    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoRel (Empresa,Redutor,Classificacao,Descricao,Elementar,Grupo,GrupoGeral)" + Chr(13)
                    SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ",'99999-0','7','RESULTADO','B','7','7' FROM DUAL"
                    AbreTabela.SqlSELECT (SQL)
                    '*****************************************************************************************************************
                    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoRel (Empresa,Redutor,Classificacao,Descricao,Elementar,Grupo,GrupoGeral)" + Chr(13)
                    SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ",'99999-1','71','RESULTADO DO EXERCICIO','B','71','7' FROM DUAL"
                    AbreTabela.SqlSELECT (SQL)
                    '*****************************************************************************************************************
                    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoRel (Empresa,Redutor,Classificacao,Descricao,Elementar,Grupo,GrupoGeral)" + Chr(13)
                    SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ",'99999-2','7101','LUCRO OU PREJUIZO','B','7101','7' FROM DUAL"
                    AbreTabela.SqlSELECT (SQL)
                    '*****************************************************************************************************************
                    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoRel (Empresa,Redutor,Classificacao,Descricao,Elementar,Grupo,GrupoGeral)" + Chr(13)
                    SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ",'99999-3','710101','LUCRO OU PREJUIZO DO EXERCICIO','B','710101','7' FROM DUAL"
                    AbreTabela.SqlSELECT (SQL)
                    '*****************************************************************************************************************
                    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoRel (Empresa,Redutor,Classificacao,Descricao,Elementar,Grupo,GrupoGeral)" + Chr(13)
                    SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ",'99999-4','71010199999-4','LUCRO OU PREJUIZO DO EXERCICIO','E','710101','7' FROM DUAL"
                    AbreTabela.SqlSELECT (SQL)
                End If
                '*****************************************************************************************************************
            End If
            '*********************************************************************************************************************
        Next MesMes
    End If
    '*****************************************************************************************************************************
    If OptTrim(6).Value = True Then
        '*************************************************************************************************************************
        Me.Caption = "Totalizando Mensal  ...": DoEvents
        '*************************************************************************************************************************
        SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET " + Chr(13)
        SQL = SQL + " SaldoInicial = NVL(SaldoInicial,0) , " + Chr(13)
        SQL = SQL + " Debito       = NVL(Debito      ,0) , " + Chr(13)
        SQL = SQL + " Credito      = NVL(Credito     ,0) , " + Chr(13)
        SQL = SQL + " SaldoFinal   = NVL(SaldoFinal  ,0)   " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET " + Chr(13)
        SQL = SQL + " Debito = ABS(SaldoFinal)" + Chr(13)
        SQL = SQL + " WHERE SaldoFinal < 0" + Chr(13)
        SQL = SQL + " AND SUBSTR(Classificacao,1,1)='7'"
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET " + Chr(13)
        SQL = SQL + " Credito =  ABS(SaldoFinal)" + Chr(13)
        SQL = SQL + " WHERE SaldoFinal > 0" + Chr(13)
        SQL = SQL + " AND SUBSTR(Classificacao,1,1)='7'"
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldoMesRel"
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldoMesRel AS" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " Redutor," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Classificacao," + Chr(13)
        SQL = SQL + " Elementar," + Chr(13)
        SQL = SQL + " 0 as SaldoFinal01," + Chr(13)
        SQL = SQL + " 0 as SaldoFinal02," + Chr(13)
        SQL = SQL + " 0 as SaldoFinal03," + Chr(13)
        SQL = SQL + " 0 as SaldoFinal04," + Chr(13)
        SQL = SQL + " 0 as SaldoFinal05," + Chr(13)
        SQL = SQL + " 0 as SaldoFinal06," + Chr(13)
        SQL = SQL + " 0 as SaldoFinal07," + Chr(13)
        SQL = SQL + " 0 as SaldoFinal08," + Chr(13)
        SQL = SQL + " 0 as SaldoFinal09," + Chr(13)
        SQL = SQL + " 0 as SaldoFinal10," + Chr(13)
        SQL = SQL + " 0 as SaldoFinal11," + Chr(13)
        SQL = SQL + " 0 as SaldoFinal12," + Chr(13)
        SQL = SQL + " 0 as SaldoFinal" + Chr(13)
        SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContPlanoRel" + Chr(13)
        SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND    Classificacao >= " + MSqlStr("3") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        For MesMes = 1 To 12
            '*********************************************************************************************************************
            DatMesMes = PFormat(MesMes, "##") + Format(TblWorkEmp("Data"), "YY")
            '*********************************************************************************************************************
            Me.Caption = "Totalizando - Mês : " + DatMesMes + " ...": DoEvents
            '*********************************************************************************************************************
            If UsuarioBanco <> "PG" Then
                SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoMesRel T SET" + Chr(13)
                SQL = SQL + " T.SaldoFinal" + Left(DatMesMes, 2) + " =  NVL((SELECT Credito - Debito FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel S" + Chr(13)
                SQL = SQL + "                                                WHERE T.Redutor = S.Redutor" + Chr(13)
                SQL = SQL + "                                                AND   T.Empresa = S.Empresa" + Chr(13)
                SQL = SQL + "                                                AND   S.MesAno = " + MSqlStr(DatMesMes) + Chr(13)
                SQL = SQL + "                                               )" + Chr(13)
                SQL = SQL + "                                             ,0)" + Chr(13)
                SQL = SQL + " WHERE EXISTS            (SELECT 1 FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel X" + Chr(13)
                SQL = SQL + "                          WHERE T.Redutor = X.Redutor" + Chr(13)
                SQL = SQL + "                          AND   T.Empresa = X.Empresa" + Chr(13)
                SQL = SQL + "                          AND   X.MesAno = " + MSqlStr(DatMesMes) + Chr(13)
                SQL = SQL + "                         )"
                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = " SELECT Empresa,Redutor, Credito - Debito AS Valor" + Chr(13)
                SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
                SQL = SQL + " WHERE MesAno = " + MSqlStr(DatMesMes) + Chr(13)
                Set TblConsUpt = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsUpt.EOF) Then
                    TblConsUpt.MoveFirst
                    While Not (TblConsUpt.EOF)
                        SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoMesRel SET" + Chr(13)
                        SQL = SQL + " SaldoFinal" + Left(DatMesMes, 2) + " = " + MSqlNum(TblConsUpt("Valor")) + Chr(13)
                        SQL = SQL + " WHERE Redutor =  " + MSqlStr(TblConsUpt("Redutor")) + Chr(13)
                        SQL = SQL + " AND   Empresa =  " + MSqlStr(TblConsUpt("Empresa"))
                        AbreTabela.SqlSELECT (SQL)
                        TblConsUpt.MoveNext
                    Wend
                End If
                Set TblConsUpt = Nothing
            End If
            '*********************************************************************************************************************
        Next MesMes
        '*************************************************************************************************************************
        Me.Caption = "Analisando Contas Sem Movimento ...": DoEvents
        '*************************************************************************************************************************
        SQL = "DELETE " + "T" + UsuarioCodigo + "_ContPlanoSaldoMesRel" + Chr(13)
        SQL = SQL + " WHERE SaldoFinal01 = 0 " + Chr(13)
        SQL = SQL + " AND   SaldoFinal02 = 0 " + Chr(13)
        SQL = SQL + " AND   SaldoFinal03 = 0 " + Chr(13)
        SQL = SQL + " AND   SaldoFinal04 = 0 " + Chr(13)
        SQL = SQL + " AND   SaldoFinal05 = 0 " + Chr(13)
        SQL = SQL + " AND   SaldoFinal06 = 0 " + Chr(13)
        SQL = SQL + " AND   SaldoFinal07 = 0 " + Chr(13)
        SQL = SQL + " AND   SaldoFinal08 = 0 " + Chr(13)
        SQL = SQL + " AND   SaldoFinal09 = 0 " + Chr(13)
        SQL = SQL + " AND   SaldoFinal10 = 0 " + Chr(13)
        SQL = SQL + " AND   SaldoFinal11 = 0 " + Chr(13)
        SQL = SQL + " AND   SaldoFinal12 = 0 " + Chr(13)
        SQL = SQL + " AND   Elementar = " + MSqlStr("E") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoMesRel SET " + Chr(13)
        SQL = SQL + " SaldoFinal = SaldoFinal01+SaldoFinal02+SaldoFinal03+SaldoFinal04+SaldoFinal05+SaldoFinal06+SaldoFinal07+SaldoFinal08+SaldoFinal09+SaldoFinal10+SaldoFinal11+SaldoFinal12" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio...": DoEvents
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    If OptTrim(6).Value = False Then
        Rpt = "ContBalancoResultado.Rpt"
    Else
        Rpt = "ContBalancoResultadoMes.Rpt"
    End If
    '*****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '*****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContBalancoResultado.rpt") Then
        '*************************************************************************************************************************
        Sql_ContBalancoResultado
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContBalancoResultadoMes.rpt") Then
        '*************************************************************************************************************************
        Sql_ContBalancoResultadoMes
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
    Me.Caption = Titulo: DoEvents
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
End Sub
Private Sub Sql_ContBalancoResultado()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.SaldoFinal," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Descricao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Elementar," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Grupo," + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Filtro," + Chr(13)
    SQL = SQL + "     WorkEmpObs.CCusto," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Folha," + Chr(13)
    SQL = SQL + "     ContContador.Contabilista," + Chr(13)
    SQL = SQL + "     ContContador.CnpjCpf," + Chr(13)
    SQL = SQL + "     ContContador.Crc," + Chr(13)
    SQL = SQL + "     ContContador.QualIFIcAcao," + Chr(13)
    SQL = SQL + "     ContContador.NomeDiretoR," + Chr(13)
    SQL = SQL + "     ContContador.CpfDiretoR," + Chr(13)
    SQL = SQL + "     ContContador.CrcUf," + Chr(13)
    SQL = SQL + "     ContContador.QualIFIcAcaoDiretoR," + Chr(13)
    SQL = SQL + "     Cep.Nome," + Chr(13)
    SQL = SQL + "     Cep.Uf" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoSaldoRel ContPlanoSaldoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoRel ContPlanoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContContador ContContador," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep Cep" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.Redutor = ContPlanoRel.Redutor AND" + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.Empresa = ContPlanoRel.Empresa AND" + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.Empresa = WorkEmpRel.Empresa AND" + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.Empresa = CadEmpresa.Codigo AND" + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.Empresa = WorkEmpObs.Empresa AND" + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.Empresa = ContContador.Empresa AND" + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Grupo ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Elementar ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Descricao ASC" + Chr(13)
End Sub
Private Sub Sql_ContBalancoResultadoMes()
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.SaldoFinal01," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.SaldoFinal02," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.SaldoFinal03," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.SaldoFinal04," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.SaldoFinal05," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.SaldoFinal06," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.SaldoFinal07," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.SaldoFinal08," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.SaldoFinal09," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.SaldoFinal10," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.SaldoFinal11," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.SaldoFinal12," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.SaldoFinal," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Descricao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Elementar," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Grupo," + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Filtro," + Chr(13)
    SQL = SQL + "     WorkEmpObs.CCusto," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Folha," + Chr(13)
    SQL = SQL + "     ContContador.Contabilista," + Chr(13)
    SQL = SQL + "     ContContador.CnpjCpf," + Chr(13)
    SQL = SQL + "     ContContador.Crc," + Chr(13)
    SQL = SQL + "     ContContador.QualIFIcAcao," + Chr(13)
    SQL = SQL + "     ContContador.NomeDiretoR," + Chr(13)
    SQL = SQL + "     ContContador.CpfDiretoR," + Chr(13)
    SQL = SQL + "     ContContador.CrcUf," + Chr(13)
    SQL = SQL + "     ContContador.QualIFIcAcaoDiretoR," + Chr(13)
    SQL = SQL + "     Cep.Nome," + Chr(13)
    SQL = SQL + "     Cep.Uf" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoSaldoMesRel ContPlanoSaldoMesRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoRel ContPlanoRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".ContContador ContContador," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".Cep Cep" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.Redutor = ContPlanoRel.Redutor AND" + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.Empresa = ContPlanoRel.Empresa AND" + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.Empresa = WorkEmpRel.Empresa AND" + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.Empresa = CadEmpresa.Codigo AND" + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.Empresa = WorkEmpObs.Empresa AND" + Chr(13)
    SQL = SQL + "     ContPlanoSaldoMesRel.Empresa = ContContador.Empresa AND" + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Grupo ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Elementar ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Descricao ASC" + Chr(13)
End Sub
Private Sub TxtFolha_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtFolha.SelStart = 0
    TxtFolha.SelLength = Len(TxtFolha)
    TxtFolha.BackColor = &H80000016
End Sub
Private Sub TxtFolha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFolha_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtFolha_LostFocus()
    MensStatusBar ""
    If Len(TxtFolha) <> 0 Then
        MascTip = "####": MascCpo = TxtFolha: Mascara: TxtFolha = MascRet
    End If
    TxtFolha.BackColor = &H80000005
End Sub

