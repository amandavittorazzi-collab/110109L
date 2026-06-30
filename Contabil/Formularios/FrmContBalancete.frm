VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.ocx"
Begin VB.Form FrmContBalancete 
   Caption         =   "Balancetes Contábeis"
   ClientHeight    =   6405
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11505
   FillColor       =   &H8000000F&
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
   ForeColor       =   &H8000000F&
   Icon            =   "FrmContBalancete.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Crystal.CrystalReport ImprimirTxt 
      Left            =   -60
      Top             =   6150
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      Destination     =   2
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileType   =   2
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowGroupTree=   -1  'True
      WindowShowSearchBtn=   -1  'True
      WindowShowPrintSetupBtn=   -1  'True
   End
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
      Begin VB.Frame FraPeriodo 
         Height          =   1005
         Left            =   210
         TabIndex        =   24
         Top             =   1500
         Width           =   4245
         Begin VB.TextBox TxtDataMax 
            Alignment       =   2  'Center
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   2940
            MaxLength       =   10
            TabIndex        =   26
            Top             =   400
            Width           =   1000
         End
         Begin VB.TextBox TxtDataMin 
            Alignment       =   2  'Center
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   1530
            MaxLength       =   10
            TabIndex        =   25
            Top             =   400
            Width           =   1000
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "à"
            Height          =   210
            Left            =   2670
            TabIndex        =   28
            Top             =   400
            Width           =   90
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Mês/Ano  :"
            Height          =   210
            Left            =   660
            TabIndex        =   27
            Top             =   400
            Width           =   780
         End
      End
      Begin VB.CommandButton CmdContBalanceteII 
         Height          =   450
         Left            =   1530
         Picture         =   "FrmContBalancete.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   23
         ToolTipText     =   "Relatório com opção de Datas"
         Top             =   5670
         Width           =   1500
      End
      Begin VB.TextBox TxtRed 
         Enabled         =   0   'False
         Height          =   315
         Left            =   2650
         MaxLength       =   7
         TabIndex        =   22
         ToolTipText     =   "Inclua um Redutor ou Grupo, Conforme Opção ao Lado."
         Top             =   4665
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.OptionButton OptGru 
         Caption         =   "Grupo"
         Height          =   255
         Left            =   450
         TabIndex        =   21
         Top             =   4815
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.OptionButton OptRed 
         Caption         =   "Redutor"
         Height          =   255
         Left            =   450
         TabIndex        =   20
         Top             =   4590
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   3030
         Picture         =   "FrmContBalancete.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   5670
         Width           =   1500
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   30
         Picture         =   "FrmContBalancete.frx":091E
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   5670
         Width           =   1500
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
         Height          =   315
         Left            =   2650
         MaxLength       =   10
         TabIndex        =   11
         Top             =   5250
         Width           =   1200
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   390
         Top             =   6120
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
      Begin Threed.SSFrame FraRelatorio 
         Height          =   4050
         Left            =   120
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   7144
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
         Begin VB.Frame FraMes 
            Height          =   765
            Left            =   100
            TabIndex        =   3
            Top             =   3120
            Width           =   4155
            Begin VB.OptionButton OptMes 
               Caption         =   "Anual"
               Height          =   255
               Index           =   0
               Left            =   3090
               TabIndex        =   8
               Top             =   300
               Value           =   -1  'True
               Width           =   945
            End
            Begin VB.OptionButton OptMes 
               Caption         =   "4º Trimestre"
               Height          =   255
               Index           =   4
               Left            =   1500
               TabIndex        =   7
               Top             =   450
               Width           =   1305
            End
            Begin VB.OptionButton OptMes 
               Caption         =   "3º Trimestre"
               Height          =   255
               Index           =   3
               Left            =   1500
               TabIndex        =   6
               Top             =   180
               Width           =   1305
            End
            Begin VB.OptionButton OptMes 
               Caption         =   "2º Trimestre"
               Height          =   255
               Index           =   2
               Left            =   150
               TabIndex        =   5
               Top             =   450
               Width           =   1305
            End
            Begin VB.OptionButton OptMes 
               Caption         =   "1º Trimestre"
               Height          =   255
               Index           =   1
               Left            =   150
               TabIndex        =   4
               Top             =   180
               Width           =   1305
            End
         End
         Begin VB.ListBox ListaRelatorio 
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
            Height          =   2700
            Left            =   180
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   360
            Width           =   4035
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   4560
         TabIndex        =   9
         Top             =   180
         Width           =   6855
         _Version        =   65536
         _ExtentX        =   12091
         _ExtentY        =   10821
         _StockProps     =   14
         ForeColor       =   -2147483630
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.CheckBox ChkNivel000 
            Caption         =   "SAIR SOMENTE CONTAS NÍVEL 000"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00008000&
            Height          =   255
            Left            =   1500
            TabIndex        =   29
            Top             =   4680
            Visible         =   0   'False
            Width           =   4700
         End
         Begin VB.CheckBox ChkZero 
            Caption         =   "NÃO SAIR CONTAS SALDO FINAL ZERADO"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   1500
            TabIndex        =   31
            Top             =   5370
            Width           =   4700
         End
         Begin VB.CheckBox ChkMov 
            Caption         =   "NÃO SAIR CONTAS SEM MOVIMENTO"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800080&
            Height          =   255
            Left            =   1500
            TabIndex        =   30
            Top             =   5040
            Value           =   1  'Checked
            Width           =   4700
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   1
            Left            =   5790
            Picture         =   "FrmContBalancete.frx":0C28
            Style           =   1  'Graphical
            TabIndex        =   16
            ToolTipText     =   "Classificar"
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   3
            Left            =   6450
            Picture         =   "FrmContBalancete.frx":14F2
            Style           =   1  'Graphical
            TabIndex        =   15
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   2
            Left            =   6120
            Picture         =   "FrmContBalancete.frx":1DBC
            Style           =   1  'Graphical
            TabIndex        =   14
            Top             =   135
            Width           =   320
         End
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
            Height          =   3765
            Left            =   120
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   13
            Top             =   600
            Width           =   6660
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6180
            Picture         =   "FrmContBalancete.frx":2686
            Stretch         =   -1  'True
            Top             =   5430
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6390
            Picture         =   "FrmContBalancete.frx":2F50
            Stretch         =   -1  'True
            Top             =   5430
            Visible         =   0   'False
            Width           =   270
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
            Width           =   5655
         End
         Begin VB.Label LblDisp 
            Alignment       =   2  'Center
            BackColor       =   &H00E3FDFB&
            BorderStyle     =   1  'Fixed Single
            Height          =   255
            Left            =   120
            TabIndex        =   10
            Top             =   5760
            Width           =   6615
         End
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Próxima Pagina :"
         Height          =   210
         Left            =   450
         TabIndex        =   12
         Top             =   5250
         Width           =   1185
      End
   End
End
Attribute VB_Name = "FrmContBalancete"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Titulo As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    ListaRelatorio_Click
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '****************************************************************************************************************************
    CmdImpOk.Enabled = False
    '****************************************************************************************************************************
    FraPeriodo.Left = 150
    FraPeriodo.Top = 4600
    TxtDataMin = Format(TblWorkEmp("Data"), "MM/YYYY")
    TxtDataMax = Format(TblWorkEmp("Data"), "MM/YYYY")
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    CarregaCCusto
    '****************************************************************************************************************************
    VincularTudo
    '****************************************************************************************************************************
    TxtUltPagina = "1"
    Screen.MousePointer = 0
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub Relatorios()
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    '****************************************************************************************************************************
    Open Arq For Output As #1
    Print #1, "Titulo                                  NomedoRpt"
    Print #1, "*Balancete                              ContBalancete.rpt"
    Print #1, "*Balancete Trimestral                   ContBalanceteTri.rpt"
    Print #1, "*Balancete Cumulativo                   ContBalanceteCum.rpt"
    Print #1, "*Balancete Periodo                      ContBalancetePer.rpt"
    Print #1, "*Balanco Patrimonial                    ContBalanco.rpt"
    Print #1, "*Balanco Patrimonial Sintético          ContBalSintetico.rpt"
    Print #1, Chr(187) + "Balancete em Excel                     ContBalancete.rpt"
    Close #1
    '****************************************************************************************************************************
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        Nome = Trim(Left(WW, 40))
        Rpt = UCase(Trim(Mid(WW, 41)))
        Rpt = Replace(Rpt, UCase(".Rpt"), "")
        If (ArquivExiste(CaminhoRelatorio + Rpt + ".Rpt")) Then
            ListaRelatorio.AddItem (Left(UCase(Nome) + Space(40), 40) + UCase(Rpt))
        End If
    Wend
    Close #1
End Sub
Private Sub ListaRelatorio_Click()
    LblDisp = Trim(Left(ListaRelatorio.List(ListaRelatorio.ListIndex), 120))
    FraMes.Visible = False
    OptGru.Visible = False
    TxtRed.Visible = False
    OptRed.Visible = False
    ListaRelatorio.Height = 3360
    FraPeriodo.Visible = False
    If InStr(UCase(LblDisp), UCase("ContBalanceteCum")) <> 0 Then
       FraMes.Visible = True
       ListaRelatorio.Height = 2700
    End If
    ChkNivel000.Visible = False
    If UCase(Trim(Right(UCase(LblDisp), 20))) = UCase("ContBalancete") <> 0 Or InStr(UCase(LblDisp), UCase("ContBalancetePer")) <> 0 Or InStr(UCase(LblDisp), UCase("ContBalanceteCum")) <> 0 Then
        ChkNivel000.Visible = True
        TxtRed.Visible = True
        OptGru.Visible = True
        OptRed.Visible = True
    End If
    
    If InStr(UCase(LblDisp), UCase("ContBalancetePer")) <> 0 Then
      
       FraPeriodo.Visible = True
       TxtDataMin.SetFocus
    End If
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
    SQL = SQL + "            AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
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
    ListaAnalise.ListIndex = -1
    ListaAnalise.TopIndex = 0
    ListaAnalise.Visible = True
    DoEvents
    Screen.MousePointer = 0
End Sub
Private Sub VincularTudo()
    ListaAnalise.Visible = False
    CmdLista(AIndex * 10 + 2).ToolTipText = ""
    For A = 0 To ListaAnalise.ListCount - 1
        ListaAnalise.Selected(A) = True
    Next A
    CmdLista(AIndex * 10 + 1).ToolTipText = ""
    ListaAnalise.ListIndex = -1
    CmdLista(AIndex * 10 + 2).ToolTipText = "Limpar"
    CmdLista(AIndex * 10 + 2).Picture = ImgLista(1).Picture
    CmdLista(AIndex * 10 + 3).Enabled = True
    ListaAnalise.Visible = True
    '*************************************************************************************************************************
    CmdImpOk.Enabled = True
    '*************************************************************************************************************************
    Me.Caption = "Balancetes Contábeis ...": DoEvents
    '*************************************************************************************************************************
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
Private Sub CmdImpOK_Click()
   '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpPeriodoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpPeriodoRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " Periodo       VARCHAR2(100)  " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpPeriodoRel" + Chr(13)
    SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + " AS EMPRESA,'PERIODO : " + Format(MDataPri(TblWorkEmp("Data")), "DD/MM/YYYY") + " A " + Format(MDataUlt(TblWorkEmp("Data")), "DD/MM/YYYY") + "' AS PERIODO FROM DUAL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContMaxGrRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContMaxGrRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " MaxGrupo      VARCHAR2(1)    " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContMaxGrRel" + Chr(13)
    SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa,MAX(SUBSTR(Classificacao,1,1)) AS MaxGrupo " + Chr(13)
    SQL = SQL + " FROM ContPlano" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If InStr(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase("ContBalanco")) <> 0 Then
        '************************************************************************************************************************
        ContBalancoRel
        '************************************************************************************************************************
        VincularTudo
        '************************************************************************************************************************
        Exit Sub
        '************************************************************************************************************************
    End If
    If InStr(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase("ContBalanceteCum")) <> 0 Then
        '************************************************************************************************************************
        ContBalanceteCumRel
        '************************************************************************************************************************
        VincularTudo
        '************************************************************************************************************************
        Exit Sub
        '************************************************************************************************************************
    End If
    If InStr(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase("ContBalanceteTri")) <> 0 Then
        '************************************************************************************************************************
        ContBalanceteTriRel
        '************************************************************************************************************************
        VincularTudo
        '************************************************************************************************************************
       Exit Sub
        '************************************************************************************************************************
    End If
    If InStr(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase("ContBalancetePer")) <> 0 Then
        '************************************************************************************************************************
        ContBalancetePerRel
        '************************************************************************************************************************
        VincularTudo
        '************************************************************************************************************************
        Exit Sub
        '************************************************************************************************************************
    End If
    If InStr(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase("ContBalSintetico")) <> 0 Then
        '************************************************************************************************************************
        ContBalSinteticoRel
        '************************************************************************************************************************
        VincularTudo
        '************************************************************************************************************************
        Exit Sub
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    ContBalancete
    '****************************************************************************************************************************
    VincularTudo
    '****************************************************************************************************************************
End Sub
Private Sub ContBalancetePerRel()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Me.Caption = "Zerando a Tabela ...": DoEvents
    '****************************************************************************************************************************
    LblDisp = Trim(Left(ListaRelatorio.List(ListaRelatorio.ListIndex), 120))
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " DataBase      DATE          ," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)," + Chr(13)
    SQL = SQL + " Periodo       VARCHAR2(100)," + Chr(13)
    SQL = SQL + " UltPagina     NUMBER(4)      " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Filtro = "C.CUSTOS:"
    For A = 0 To ListaAnalise.ListCount - 1
        If ListaAnalise.Selected(A) = True Then
            Filtro = Filtro + Right(ListaAnalise.List(A), 5) + " "
        End If
    Next A
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " (Empresa,DataBase,Filtro,Periodo,UltPagina)" + Chr(13)
    SQL = SQL + " VALUES ("
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + " " + MSqlDat(TxtData) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr(Left(Replace(Filtro, " )", ")"), 2048)) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr("Periodo : " + TxtDataMin + " A " + TxtDataMax) + "," + Chr(13)
    SQL = SQL + AspTip + CStr(Val(TxtUltPagina) - 1) + AspTip + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContBalancetePerRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando a Tabela ...": DoEvents
    '****************************************************************************************************************************
    DataBase = Left(TxtDataMin, 2) + Right(TxtDataMin, 2)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContBalancetePerRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " Classificacao VARCHAR2(13)  ," + Chr(13)
    SQL = SQL + " Descricao     VARCHAR2(50)  ," + Chr(13)
    SQL = SQL + " Elementar     VARCHAR2(1)   ," + Chr(13)
    SQL = SQL + " Anterior      NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Debito        NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Credito       NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Saldo         NUMBER(16,4)   " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContBalancetePerRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa," + Chr(13)
    SQL = SQL + " P.Classificacao," + Chr(13)
    SQL = SQL + " P.Descricao," + Chr(13)
    SQL = SQL + " P.Elementar," + Chr(13)
    SQL = SQL + " V.Anterior," + Chr(13)
    SQL = SQL + " V.Debito," + Chr(13)
    SQL = SQL + " V.Credito," + Chr(13)
    SQL = SQL + " V.Saldo" + Chr(13)
    SQL = SQL + " FROM ContPlano P," + Chr(13)
    SQL = SQL + "     (" + Chr(13)
    SQL = SQL + "      SELECT Classificacao," + Chr(13)
    SQL = SQL + "      SUM(Anterior)  AS Anterior," + Chr(13)
    SQL = SQL + "      SUM(Debito)    AS Debito," + Chr(13)
    SQL = SQL + "      SUM(Credito)   AS Credito," + Chr(13)
    SQL = SQL + "      SUM (Saldo)    AS Saldo" + Chr(13)
    SQL = SQL + "      FROM (" + Chr(13)
    SQL = SQL + "            SELECT Classificacao," + Chr(13)
    SQL = SQL + "            SUM(SaldoInicial) AS Anterior," + Chr(13)
    SQL = SQL + "            0 AS Debito," + Chr(13)
    SQL = SQL + "            0 AS Credito," + Chr(13)
    SQL = SQL + "            0 AS Saldo" + Chr(13)
    SQL = SQL + "            FROM ContPlanoSaldoCC" + Chr(13)
    SQL = SQL + "            WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "            AND MesAno = " + MSqlStr(DataBase) + Chr(13)
    SQL = SQL + "            AND Classificacao <> '00000000000-0'" + Chr(13)
    SQL = SQL + "           " + PLstSel("A", ListaAnalise, 5, "R", True, "CCusto") + Chr(13)
    SQL = SQL + "            GROUP BY Classificacao" + Chr(13)
    '****************************************************************************************************************************
    While Not (MDataInv(DataBase) > MDataInv(Left(TxtDataMax, 2) + Right(TxtDataMax, 2)))
        SQL = SQL + "            UNION ALL" + Chr(13)
    
        SQL = SQL + "            SELECT P.Classificacao," + Chr(13)
        SQL = SQL + "            0 AS Anterior," + Chr(13)
        SQL = SQL + "            SUM(C.Valor) AS Debito," + Chr(13)
        SQL = SQL + "            0 AS Credito," + Chr(13)
        SQL = SQL + "            0 AS Saldo" + Chr(13)
        SQL = SQL + "            FROM ContLancamento L,ContPlano P,ContLancamentoCCusto C" + Chr(13)
        SQL = SQL + "            WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "            AND P.Empresa = L.Empresa" + Chr(13)
        SQL = SQL + "            AND L.Registro = C.Registro" + Chr(13)
        SQL = SQL + "            AND L.Data " + MSqlDatBt(MDataPri(DataBase), MDataUlt(DataBase)) + Chr(13)
        SQL = SQL + "            AND L.Debite = P.Redutor" + Chr(13)
        If InStr(UCase(LblDisp), UCase("Sem Fechamento")) <> 0 Then
           SQL = SQL + "            AND L.Lote <> '999999'" + Chr(13)
        End If
        SQL = SQL + "            AND C.DC = 'D'" + Chr(13)
        SQL = SQL + "           " + PLstSel("A", ListaAnalise, 5, "R", True, "C.CCusto") + Chr(13)
        SQL = SQL + "            GROUP BY P.Classificacao" + Chr(13)
        
        SQL = SQL + "            UNION ALL" + Chr(13)
        
        SQL = SQL + "            SELECT P.Classificacao," + Chr(13)
        SQL = SQL + "            0 AS Anterior," + Chr(13)
        SQL = SQL + "            0 AS Debito," + Chr(13)
        SQL = SQL + "            SUM(C.Valor) AS Credito," + Chr(13)
        SQL = SQL + "            0 AS Saldo" + Chr(13)
        SQL = SQL + "            FROM ContLancamento L,ContPlano P,ContLancamentoCCusto C" + Chr(13)
        SQL = SQL + "            WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "            AND P.Empresa = L.Empresa" + Chr(13)
        SQL = SQL + "            AND L.Registro = C.Registro" + Chr(13)
        SQL = SQL + "            AND L.Data " + MSqlDatBt(MDataPri(DataBase), MDataUlt(DataBase)) + Chr(13)
        SQL = SQL + "            AND L.Credite = P.Redutor" + Chr(13)
         If InStr(UCase(LblDisp), UCase("Sem Fechamento")) <> 0 Then
           SQL = SQL + "            AND L.Lote <> '999999'" + Chr(13)
        End If
        SQL = SQL + "            AND C.DC = 'C'" + Chr(13)
        SQL = SQL + "           " + PLstSel("A", ListaAnalise, 5, "R", True, "C.CCusto") + Chr(13)
        SQL = SQL + "            GROUP BY P.Classificacao" + Chr(13)
        DataBase = MDataPrx(DataBase)
    Wend
    SQL = SQL + "           ) A" + Chr(13)
    SQL = SQL + "      GROUP BY Classificacao" + Chr(13)
    SQL = SQL + "     ) V" + Chr(13)
    SQL = SQL + " WHERE P.Classificacao = V.Classificacao" + Chr(13)
    SQL = SQL + " AND P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND P.Redutor <> '00000-0'"
    '****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (CCusto) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX  IX_ContBalancetePerRel_009  ON T" + UsuarioCodigo + "_ContBalancetePerRel (EMPRESA)          TABLESPACE INDICES COMPUTE STATISTICS"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (Classificacao) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX  IX_ContBalancetePerRel_010  ON T" + UsuarioCodigo + "_ContBalancetePerRel (CLASSIFICACAO)    TABLESPACE INDICES COMPUTE STATISTICS"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Ajustando Saldos ...": DoEvents
    '****************************************************************************************************************************
    SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContBalancetePerRel P SET" + Chr(13)
    SQL = SQL + " Anterior  = (SELECT SUM(V.Anterior)  FROM " + "T" + UsuarioCodigo + "_ContBalancetePerRel V WHERE SUBSTR(V.Classificacao,1,LENGTH(P.Classificacao)) = P.Classificacao AND V.Elementar = 'E')," + Chr(13)
    SQL = SQL + " Debito  = (SELECT SUM(V.Debito)  FROM " + "T" + UsuarioCodigo + "_ContBalancetePerRel V WHERE SUBSTR(V.Classificacao,1,LENGTH(P.Classificacao)) = P.Classificacao AND V.Elementar = 'E')," + Chr(13)
    SQL = SQL + " Credito = (SELECT SUM(V.Credito) FROM " + "T" + UsuarioCodigo + "_ContBalancetePerRel V WHERE SUBSTR(V.Classificacao,1,LENGTH(P.Classificacao)) = P.Classificacao AND V.Elementar = 'E') " + Chr(13)
    SQL = SQL + " WHERE Elementar = 'B'"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Ajustando Totais ...": DoEvents
    '****************************************************************************************************************************
    SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContBalancetePerRel SET" + Chr(13)
    SQL = SQL + " Saldo = Anterior - Debito + Credito"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If ChkMov.Value = 1 Then
        SQL = " DELETE " + "T" + UsuarioCodigo + "_ContBalancetePerRel" + Chr(13)
        SQL = SQL + " WHERE ABS(Anterior) = 0 " + Chr(13)
        SQL = SQL + " AND   ABS(Debito) = 0 " + Chr(13)
        SQL = SQL + " AND   ABS(Credito) = 0 " + Chr(13)
        SQL = SQL + " AND   ABS(Saldo) = 0 " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
   'If ChkMov.Value = 1 Then
   '    SQL = " DELETE " + "T" + UsuarioCodigo + "_ContBalancetePerRel" + Chr(13)
   '    SQL = SQL + " WHERE ABS(Saldo) = 0 " + Chr(13)
   '    AbreTabela.SqlSELECT (SQL)
   'End If
    '****************************************************************************************************************************
    Me.Caption = "Gerando Tabela C.Custo ...": DoEvents
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContBalancetePerEmpRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContBalancetePerEmpRel AS " + Chr(13)
    SQL = SQL + " SELECT * FROM CadEmpresa" + Chr(13)
    SQL = SQL + PLstSel("W", ListaAnalise, 5, "R", True, "'000'||Codigo") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando o Relatório ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    Rpt = "ContBalancetePer.rpt"
    '*****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '*****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContBalancetePer.rpt") Then
        '*************************************************************************************************************************
         Sql_ContBalancetePer
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Sql_ContBalancetePer()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     ContBalancetePerRel.Empresa," + Chr(13)
    SQL = SQL + "     ContBalancetePerRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContBalancetePerRel.Descricao," + Chr(13)
    SQL = SQL + "     ContBalancetePerRel.Anterior," + Chr(13)
    SQL = SQL + "     ContBalancetePerRel.Debito," + Chr(13)
    SQL = SQL + "     ContBalancetePerRel.Credito," + Chr(13)
    SQL = SQL + "     ContBalancetePerRel.Saldo," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     ContPlano.Elementar," + Chr(13)
    SQL = SQL + "     ContPlano.Grupo," + Chr(13)
    SQL = SQL + "     ContPlano.GrupoGeral," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContBalancetePerRel ContBalancetePerRel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".ContPlano ContPlano" + Chr(13)
    SQL = SQL + " WHERE ContBalancetePerRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContBalancetePerRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContBalancetePerRel.Classificacao = ContPlano.Classificacao" + Chr(13)
    SQL = SQL + " AND   ContBalancetePerRel.Empresa = ContPlano.Empresa" + Chr(13)
    SQL = SQL + " AND   ContBalancetePerRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    If ChkNivel000.Value = 1 Then
       SQL = SQL + " AND   (ContPlano.Nivel = '000' OR ContPlano.Elementar = 'B') " + Chr(13)
    End If
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContPlano.GrupoGeral ASC," + Chr(13)
    SQL = SQL + "     ContPlano.Grupo ASC," + Chr(13)
    SQL = SQL + "     ContPlano.Elementar ASC," + Chr(13)
    SQL = SQL + "     ContBalancetePerRel.Descricao ASC" + Chr(13)
End Sub
Private Sub ContBalanceteTriRel()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Me.Caption = "Zerando a Tabela ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " DataBase      DATE          ," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)," + Chr(13)
    SQL = SQL + " UltPagina     NUMBER(4)      " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Filtro = "C.CUSTOS:"
    For A = 0 To ListaAnalise.ListCount - 1
        If ListaAnalise.Selected(A) = True Then
            Filtro = Filtro + Right(ListaAnalise.List(A), 5) + " "
        End If
    Next A
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " (Empresa,DataBase,Filtro,UltPagina)" + Chr(13)
    SQL = SQL + " VALUES ("
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + " " + MSqlDat(TxtData) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr(Left(Replace(Filtro, " )", ")"), 2048)) + "," + Chr(13)
    SQL = SQL + AspTip + CStr(Val(TxtUltPagina) - 1) + AspTip + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContBalanceteTriRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando a Tabela ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContBalanceteTriRel AS" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa," + Chr(13)
    SQL = SQL + " P.Classificacao," + Chr(13)
    SQL = SQL + " P.Descricao," + Chr(13)
    SQL = SQL + " P.Elementar," + Chr(13)
    SQL = SQL + " V.Anterior," + Chr(13)
    SQL = SQL + " V.Debito_1," + Chr(13)
    SQL = SQL + " V.Credito_1," + Chr(13)
    SQL = SQL + " V.Saldo_1," + Chr(13)
    SQL = SQL + " V.Debito_2," + Chr(13)
    SQL = SQL + " V.Credito_2," + Chr(13)
    SQL = SQL + " V.Saldo_2," + Chr(13)
    SQL = SQL + " V.Debito_3," + Chr(13)
    SQL = SQL + " V.Credito_3," + Chr(13)
    SQL = SQL + " V.Saldo_3," + Chr(13)
    SQL = SQL + " V.Debito_4," + Chr(13)
    SQL = SQL + " V.Credito_4," + Chr(13)
    SQL = SQL + " V.Saldo_4" + Chr(13)
    SQL = SQL + " FROM ContPlano P," + Chr(13)
    SQL = SQL + "     (" + Chr(13)
    SQL = SQL + "      SELECT Classificacao," + Chr(13)
    SQL = SQL + "      SUM(Anterior)  AS Anterior," + Chr(13)
    SQL = SQL + "      SUM(Debito_1)  AS Debito_1," + Chr(13)
    SQL = SQL + "      SUM(Credito_1) AS Credito_1," + Chr(13)
    SQL = SQL + "      SUM(Saldo_1)   AS Saldo_1," + Chr(13)
    SQL = SQL + "      SUM(Debito_2)  AS Debito_2," + Chr(13)
    SQL = SQL + "      SUM(Credito_2) AS Credito_2," + Chr(13)
    SQL = SQL + "      SUM(Saldo_2)   AS Saldo_2," + Chr(13)
    SQL = SQL + "      SUM(Debito_3)  AS Debito_3," + Chr(13)
    SQL = SQL + "      SUM(Credito_3) AS Credito_3," + Chr(13)
    SQL = SQL + "      SUM(Saldo_3)   AS Saldo_3," + Chr(13)
    SQL = SQL + "      SUM(Debito_4)  AS Debito_4," + Chr(13)
    SQL = SQL + "      SUM(Credito_4) AS Credito_4," + Chr(13)
    SQL = SQL + "      SUM (Saldo_4)  AS Saldo_4" + Chr(13)
    SQL = SQL + "      FROM (" + Chr(13)
    SQL = SQL + "            SELECT Classificacao," + Chr(13)
    SQL = SQL + "            SUM(SaldoInicial) AS Anterior," + Chr(13)
    SQL = SQL + "            0 AS Debito_1," + Chr(13)
    SQL = SQL + "            0 AS Credito_1," + Chr(13)
    SQL = SQL + "            0 AS Saldo_1," + Chr(13)
    SQL = SQL + "            0 AS Debito_2," + Chr(13)
    SQL = SQL + "            0 AS Credito_2," + Chr(13)
    SQL = SQL + "            0 AS Saldo_2," + Chr(13)
    SQL = SQL + "            0 AS Debito_3," + Chr(13)
    SQL = SQL + "            0 AS Credito_3," + Chr(13)
    SQL = SQL + "            0 AS Saldo_3," + Chr(13)
    SQL = SQL + "            0 AS Debito_4," + Chr(13)
    SQL = SQL + "            0 AS Credito_4," + Chr(13)
    SQL = SQL + "            0 AS Saldo_4" + Chr(13)
    SQL = SQL + "            FROM ContPlanoSaldoCC" + Chr(13)
    SQL = SQL + "            WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "            AND MesAno = " + MSqlStr("01" + Format(TblWorkEmp("Data"), "YY")) + Chr(13)
    SQL = SQL + "            AND Classificacao <> '00000000000-0'" + Chr(13)
    SQL = SQL + "           " + PLstSel("A", ListaAnalise, 5, "R", True, "CCusto") + Chr(13)
    SQL = SQL + "            GROUP BY Classificacao" + Chr(13)
    
    SQL = SQL + "            UNION ALL" + Chr(13)
    
    SQL = SQL + "            SELECT P.Classificacao," + Chr(13)
    SQL = SQL + "            0 AS Anterior," + Chr(13)
    SQL = SQL + "            SUM(C.Valor) AS Debito_1," + Chr(13)
    SQL = SQL + "            0 AS Credito_1," + Chr(13)
    SQL = SQL + "            0 AS Saldo_1," + Chr(13)
    SQL = SQL + "            0 AS Debito_2," + Chr(13)
    SQL = SQL + "            0 AS Credito_2," + Chr(13)
    SQL = SQL + "            0 AS Saldo_2," + Chr(13)
    SQL = SQL + "            0 AS Debito_3," + Chr(13)
    SQL = SQL + "            0 AS Credito_3," + Chr(13)
    SQL = SQL + "            0 AS Saldo_3," + Chr(13)
    SQL = SQL + "            0 AS Debito_4," + Chr(13)
    SQL = SQL + "            0 AS Credito_4," + Chr(13)
    SQL = SQL + "            0 AS Saldo_4" + Chr(13)
    SQL = SQL + "            FROM ContLancamento L,ContPlano P,ContLancamentoCCusto C" + Chr(13)
    SQL = SQL + "            WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "            AND P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "            AND L.Registro = C.Registro" + Chr(13)
    SQL = SQL + "            AND L.Data " + MSqlDatBt("01/01/" + Format(TblWorkEmp("Data"), "YYYY"), "31/03/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    SQL = SQL + "            AND L.Debite = P.Redutor" + Chr(13)
    SQL = SQL + "            AND L.Lote <> '999999'" + Chr(13)
    SQL = SQL + "            AND C.DC = 'D'" + Chr(13)
    SQL = SQL + "           " + PLstSel("A", ListaAnalise, 5, "R", True, "C.CCusto") + Chr(13)
    SQL = SQL + "            GROUP BY P.Classificacao" + Chr(13)
    
    SQL = SQL + "            UNION ALL" + Chr(13)
    
    SQL = SQL + "            SELECT P.Classificacao," + Chr(13)
    SQL = SQL + "            0 AS Anterior," + Chr(13)
    SQL = SQL + "            0 AS Debito_1," + Chr(13)
    SQL = SQL + "            SUM(C.Valor) AS Credito_1," + Chr(13)
    SQL = SQL + "            0 AS Saldo_1," + Chr(13)
    SQL = SQL + "            0 AS Debito_2," + Chr(13)
    SQL = SQL + "            0 AS Credito_2," + Chr(13)
    SQL = SQL + "            0 AS Saldo_2," + Chr(13)
    SQL = SQL + "            0 AS Debito_3," + Chr(13)
    SQL = SQL + "            0 AS Credito_3," + Chr(13)
    SQL = SQL + "            0 AS Saldo_3," + Chr(13)
    SQL = SQL + "            0 AS Debito_4," + Chr(13)
    SQL = SQL + "            0 AS Credito_4," + Chr(13)
    SQL = SQL + "            0 AS Saldo_4" + Chr(13)
    SQL = SQL + "            FROM ContLancamento L,ContPlano P,ContLancamentoCCusto C" + Chr(13)
    SQL = SQL + "            WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "            AND P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "            AND L.Registro = C.Registro" + Chr(13)
    SQL = SQL + "            AND L.Data " + MSqlDatBt("01/01/" + Format(TblWorkEmp("Data"), "YYYY"), "31/03/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    SQL = SQL + "            AND L.Credite = P.Redutor" + Chr(13)
    SQL = SQL + "            AND L.Lote <> '999999'" + Chr(13)
    SQL = SQL + "            AND C.DC = 'C'" + Chr(13)
    SQL = SQL + "           " + PLstSel("A", ListaAnalise, 5, "R", True, "C.CCusto") + Chr(13)
    SQL = SQL + "            GROUP BY P.Classificacao" + Chr(13)
    
    SQL = SQL + "            UNION ALL" + Chr(13)
    
    SQL = SQL + "            SELECT P.Classificacao," + Chr(13)
    SQL = SQL + "            0 AS Anterior," + Chr(13)
    SQL = SQL + "            0 AS Debito_1," + Chr(13)
    SQL = SQL + "            0 AS Credito_1," + Chr(13)
    SQL = SQL + "            0 AS Saldo_1," + Chr(13)
    SQL = SQL + "            SUM(C.Valor) AS Debito_2," + Chr(13)
    SQL = SQL + "            0 AS Credito_2," + Chr(13)
    SQL = SQL + "            0 AS Saldo_2," + Chr(13)
    SQL = SQL + "            0 AS Debito_3," + Chr(13)
    SQL = SQL + "            0 AS Credito_3," + Chr(13)
    SQL = SQL + "            0 AS Saldo_3," + Chr(13)
    SQL = SQL + "            0 AS Debito_4," + Chr(13)
    SQL = SQL + "            0 AS Credito_4," + Chr(13)
    SQL = SQL + "            0 AS Saldo_4" + Chr(13)
    SQL = SQL + "            FROM ContLancamento L,ContPlano P,ContLancamentoCCusto C" + Chr(13)
    SQL = SQL + "            WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "            AND P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "            AND L.Registro = C.Registro" + Chr(13)
    SQL = SQL + "            AND L.Data " + MSqlDatBt("01/04/" + Format(TblWorkEmp("Data"), "YYYY"), "30/06/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    SQL = SQL + "            AND L.Debite = P.Redutor" + Chr(13)
    SQL = SQL + "            AND L.Lote <> '999999'" + Chr(13)
    SQL = SQL + "            AND C.DC = 'D'" + Chr(13)
    SQL = SQL + "           " + PLstSel("A", ListaAnalise, 5, "R", True, "C.CCusto") + Chr(13)
    SQL = SQL + "            GROUP BY P.Classificacao" + Chr(13)
    
    SQL = SQL + "            UNION ALL" + Chr(13)

    SQL = SQL + "            SELECT P.Classificacao," + Chr(13)
    SQL = SQL + "            0 AS Anterior," + Chr(13)
    SQL = SQL + "            0 AS Debito_1," + Chr(13)
    SQL = SQL + "            0 AS Credito_1," + Chr(13)
    SQL = SQL + "            0 AS Saldo_1," + Chr(13)
    SQL = SQL + "            0 AS Debito_2," + Chr(13)
    SQL = SQL + "            SUM(C.Valor) AS Credito_2," + Chr(13)
    SQL = SQL + "            0 AS Saldo_2," + Chr(13)
    SQL = SQL + "            0 AS Debito_3," + Chr(13)
    SQL = SQL + "            0 AS Credito_3," + Chr(13)
    SQL = SQL + "            0 AS Saldo_3," + Chr(13)
    SQL = SQL + "            0 AS Debito_4," + Chr(13)
    SQL = SQL + "            0 AS Credito_4," + Chr(13)
    SQL = SQL + "            0 AS Saldo_4" + Chr(13)
    SQL = SQL + "            FROM ContLancamento L,ContPlano P,ContLancamentoCCusto C" + Chr(13)
    SQL = SQL + "            WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "            AND P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "            AND L.Registro = C.Registro" + Chr(13)
    SQL = SQL + "            AND L.Data " + MSqlDatBt("01/04/" + Format(TblWorkEmp("Data"), "YYYY"), "30/06/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    SQL = SQL + "            AND L.Credite = P.Redutor" + Chr(13)
    SQL = SQL + "            AND L.Lote <> '999999'" + Chr(13)
    SQL = SQL + "            AND C.DC = 'C'" + Chr(13)
    SQL = SQL + "           " + PLstSel("A", ListaAnalise, 5, "R", True, "C.CCusto") + Chr(13)
    SQL = SQL + "            GROUP BY P.Classificacao" + Chr(13)
    
    SQL = SQL + "            UNION ALL" + Chr(13)
    
    SQL = SQL + "            SELECT P.Classificacao," + Chr(13)
    SQL = SQL + "            0 AS Anterior," + Chr(13)
    SQL = SQL + "            0 AS Debito_1," + Chr(13)
    SQL = SQL + "            0 AS Credito_1," + Chr(13)
    SQL = SQL + "            0 AS Saldo_1," + Chr(13)
    SQL = SQL + "            0 AS Debito_2," + Chr(13)
    SQL = SQL + "            0 AS Credito_2," + Chr(13)
    SQL = SQL + "            0 AS Saldo_2," + Chr(13)
    SQL = SQL + "            SUM(C.Valor) AS Debito_3," + Chr(13)
    SQL = SQL + "            0 AS Credito_3," + Chr(13)
    SQL = SQL + "            0 AS Saldo_3," + Chr(13)
    SQL = SQL + "            0 AS Debito_4," + Chr(13)
    SQL = SQL + "            0 AS Credito_4," + Chr(13)
    SQL = SQL + "            0 AS Saldo_4" + Chr(13)
    SQL = SQL + "            FROM ContLancamento L,ContPlano P,ContLancamentoCCusto C" + Chr(13)
    SQL = SQL + "            WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "            AND P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "            AND L.Registro = C.Registro" + Chr(13)
    SQL = SQL + "            AND L.Data " + MSqlDatBt("01/07/" + Format(TblWorkEmp("Data"), "YYYY"), "30/09/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    SQL = SQL + "            AND L.Debite = P.Redutor" + Chr(13)
    SQL = SQL + "            AND L.Lote <> '999999'" + Chr(13)
    SQL = SQL + "            AND C.DC = 'D'" + Chr(13)
    SQL = SQL + "           " + PLstSel("A", ListaAnalise, 5, "R", True, "C.CCusto") + Chr(13)
    SQL = SQL + "            GROUP BY P.Classificacao" + Chr(13)
    
    SQL = SQL + "            UNION ALL" + Chr(13)

    SQL = SQL + "            SELECT P.Classificacao," + Chr(13)
    SQL = SQL + "            0 AS Anterior," + Chr(13)
    SQL = SQL + "            0 AS Debito_1," + Chr(13)
    SQL = SQL + "            0 AS Credito_1," + Chr(13)
    SQL = SQL + "            0 AS Saldo_1," + Chr(13)
    SQL = SQL + "            0 AS Debito_2," + Chr(13)
    SQL = SQL + "            0 AS Credito_2," + Chr(13)
    SQL = SQL + "            0 AS Saldo_2," + Chr(13)
    SQL = SQL + "            0 AS Debito_3," + Chr(13)
    SQL = SQL + "            SUM(C.Valor) AS Credito_3," + Chr(13)
    SQL = SQL + "            0 AS Saldo_3," + Chr(13)
    SQL = SQL + "            0 AS Debito_4," + Chr(13)
    SQL = SQL + "            0 AS Credito_4," + Chr(13)
    SQL = SQL + "            0 AS Saldo_4" + Chr(13)
    SQL = SQL + "            FROM ContLancamento L,ContPlano P,ContLancamentoCCusto C" + Chr(13)
    SQL = SQL + "            WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "            AND P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "            AND L.Registro = C.Registro" + Chr(13)
    SQL = SQL + "            AND L.Data " + MSqlDatBt("01/07/" + Format(TblWorkEmp("Data"), "YYYY"), "30/09/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    SQL = SQL + "            AND L.Credite = P.Redutor" + Chr(13)
    SQL = SQL + "            AND L.Lote <> '999999'" + Chr(13)
    SQL = SQL + "            AND C.DC = 'C'" + Chr(13)
    SQL = SQL + "           " + PLstSel("A", ListaAnalise, 5, "R", True, "C.CCusto") + Chr(13)
    SQL = SQL + "            GROUP BY P.Classificacao" + Chr(13)
    
    SQL = SQL + "            UNION ALL" + Chr(13)
    
    SQL = SQL + "            SELECT P.Classificacao," + Chr(13)
    SQL = SQL + "            0 AS Anterior," + Chr(13)
    SQL = SQL + "            0 AS Debito_1," + Chr(13)
    SQL = SQL + "            0 AS Credito_1," + Chr(13)
    SQL = SQL + "            0 AS Saldo_1," + Chr(13)
    SQL = SQL + "            0 AS Debito_2," + Chr(13)
    SQL = SQL + "            0 AS Credito_2," + Chr(13)
    SQL = SQL + "            0 AS Saldo_2," + Chr(13)
    SQL = SQL + "            0 AS Debito_3," + Chr(13)
    SQL = SQL + "            0 AS Credito_3," + Chr(13)
    SQL = SQL + "            0 AS Saldo_3," + Chr(13)
    SQL = SQL + "            SUM(C.Valor) AS Debito_4," + Chr(13)
    SQL = SQL + "            0 AS Credito_4," + Chr(13)
    SQL = SQL + "            0 AS Saldo_4" + Chr(13)
    SQL = SQL + "            FROM ContLancamento L,ContPlano P,ContLancamentoCCusto C" + Chr(13)
    SQL = SQL + "            WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "            AND P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "            AND L.Registro = C.Registro" + Chr(13)
    SQL = SQL + "            AND L.Data " + MSqlDatBt("01/10/" + Format(TblWorkEmp("Data"), "YYYY"), "31/12/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    SQL = SQL + "            AND L.Debite = P.Redutor" + Chr(13)
    SQL = SQL + "            AND L.Lote <> '999999'" + Chr(13)
    SQL = SQL + "            AND C.DC = 'D'" + Chr(13)
    SQL = SQL + "           " + PLstSel("A", ListaAnalise, 5, "R", True, "C.CCusto") + Chr(13)
    SQL = SQL + "            GROUP BY P.Classificacao" + Chr(13)
    
    SQL = SQL + "            UNION ALL" + Chr(13)

    SQL = SQL + "            SELECT P.Classificacao," + Chr(13)
    SQL = SQL + "            0 AS Anterior," + Chr(13)
    SQL = SQL + "            0 AS Debito_1," + Chr(13)
    SQL = SQL + "            0 AS Credito_1," + Chr(13)
    SQL = SQL + "            0 AS Saldo_1," + Chr(13)
    SQL = SQL + "            0 AS Debito_2," + Chr(13)
    SQL = SQL + "            0 AS Credito_2," + Chr(13)
    SQL = SQL + "            0 AS Saldo_2," + Chr(13)
    SQL = SQL + "            0 AS Debito_3," + Chr(13)
    SQL = SQL + "            0 AS Credito_3," + Chr(13)
    SQL = SQL + "            0 AS Saldo_3," + Chr(13)
    SQL = SQL + "            0 AS Debito_4," + Chr(13)
    SQL = SQL + "            SUM(C.Valor) AS Credito_4," + Chr(13)
    SQL = SQL + "            0 AS Saldo_4" + Chr(13)
    SQL = SQL + "            FROM ContLancamento L,ContPlano P,ContLancamentoCCusto C" + Chr(13)
    SQL = SQL + "            WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "            AND P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "            AND L.Registro = C.Registro" + Chr(13)
    SQL = SQL + "            AND L.Data " + MSqlDatBt("01/10/" + Format(TblWorkEmp("Data"), "YYYY"), "31/12/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    SQL = SQL + "            AND L.Credite = P.Redutor" + Chr(13)
    SQL = SQL + "            AND L.Lote <> '999999'" + Chr(13)
    SQL = SQL + "            AND C.DC = 'C'" + Chr(13)
    SQL = SQL + "           " + PLstSel("A", ListaAnalise, 5, "R", True, "C.CCusto") + Chr(13)
    SQL = SQL + "            GROUP BY P.Classificacao" + Chr(13)
    SQL = SQL + "           ) A " + Chr(13)
    SQL = SQL + "      GROUP BY Classificacao" + Chr(13)
    SQL = SQL + "     ) V" + Chr(13)
    SQL = SQL + " WHERE P.Classificacao = V.Classificacao" + Chr(13)
    SQL = SQL + " AND P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND P.Redutor <> '00000-0'"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Preparando Contas Básicas ...": DoEvents
    '****************************************************************************************************************************
    SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_ContBalanceteTriRel " + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " Empresa ," + Chr(13)
    SQL = SQL + " Classificacao ," + Chr(13)
    SQL = SQL + " Descricao ," + Chr(13)
    SQL = SQL + " Elementar ," + Chr(13)
    SQL = SQL + " 0,0,0,0,0,0,0,0,0,0,0,0,0" + Chr(13)
    SQL = SQL + " FROM  ContPlano " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("B") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContBalanceteTriRel "
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Descricao = " + MSqlStr("00000000000-0")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Ajustando Saldos ...": DoEvents
    '****************************************************************************************************************************
    SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContBalanceteTriRel P SET" + Chr(13)
    SQL = SQL + " Anterior  = (SELECT SUM(V.Anterior)  FROM " + "T" + UsuarioCodigo + "_ContBalanceteTriRel V WHERE SUBSTR(V.Classificacao,1,LENGTH(P.Classificacao)) = P.Classificacao AND V.Elementar = 'E')," + Chr(13)
    SQL = SQL + " Debito_1  = (SELECT SUM(V.Debito_1)  FROM " + "T" + UsuarioCodigo + "_ContBalanceteTriRel V WHERE SUBSTR(V.Classificacao,1,LENGTH(P.Classificacao)) = P.Classificacao AND V.Elementar = 'E')," + Chr(13)
    SQL = SQL + " Credito_1 = (SELECT SUM(V.Credito_1) FROM " + "T" + UsuarioCodigo + "_ContBalanceteTriRel V WHERE SUBSTR(V.Classificacao,1,LENGTH(P.Classificacao)) = P.Classificacao AND V.Elementar = 'E')," + Chr(13)
    SQL = SQL + " Debito_2  = (SELECT SUM(V.Debito_2)  FROM " + "T" + UsuarioCodigo + "_ContBalanceteTriRel V WHERE SUBSTR(V.Classificacao,1,LENGTH(P.Classificacao)) = P.Classificacao AND V.Elementar = 'E')," + Chr(13)
    SQL = SQL + " Credito_2 = (SELECT SUM(V.Credito_2) FROM " + "T" + UsuarioCodigo + "_ContBalanceteTriRel V WHERE SUBSTR(V.Classificacao,1,LENGTH(P.Classificacao)) = P.Classificacao AND V.Elementar = 'E')," + Chr(13)
    SQL = SQL + " Debito_3  = (SELECT SUM(V.Debito_3)  FROM " + "T" + UsuarioCodigo + "_ContBalanceteTriRel V WHERE SUBSTR(V.Classificacao,1,LENGTH(P.Classificacao)) = P.Classificacao AND V.Elementar = 'E')," + Chr(13)
    SQL = SQL + " Credito_3 = (SELECT SUM(V.Credito_3) FROM " + "T" + UsuarioCodigo + "_ContBalanceteTriRel V WHERE SUBSTR(V.Classificacao,1,LENGTH(P.Classificacao)) = P.Classificacao AND V.Elementar = 'E')," + Chr(13)
    SQL = SQL + " Debito_4  = (SELECT SUM(V.Debito_4)  FROM " + "T" + UsuarioCodigo + "_ContBalanceteTriRel V WHERE SUBSTR(V.Classificacao,1,LENGTH(P.Classificacao)) = P.Classificacao AND V.Elementar = 'E')," + Chr(13)
    SQL = SQL + " Credito_4 = (SELECT SUM(V.Credito_4) FROM " + "T" + UsuarioCodigo + "_ContBalanceteTriRel V WHERE SUBSTR(V.Classificacao,1,LENGTH(P.Classificacao)) = P.Classificacao AND V.Elementar = 'E') " + Chr(13)
    SQL = SQL + " WHERE Elementar = 'B'"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Ajustando Totais ...": DoEvents
    '****************************************************************************************************************************
    SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContBalanceteTriRel SET" + Chr(13)
    SQL = SQL + " Saldo_1 = Anterior - Debito_1 + Credito_1"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContBalanceteTriRel SET" + Chr(13)
    SQL = SQL + " Saldo_2 = Saldo_1 - Debito_2 + Credito_2" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContBalanceteTriRel SET" + Chr(13)
    SQL = SQL + "        Saldo_3 = Saldo_2 - Debito_3 + Credito_3"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContBalanceteTriRel SET" + Chr(13)
    SQL = SQL + "        Saldo_4 = Saldo_3 - Debito_4 + Credito_4"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE " + "T" + UsuarioCodigo + "_ContBalanceteTriRel" + Chr(13)
    SQL = SQL + " WHERE ABS(Anterior) = 0 " + Chr(13)
    SQL = SQL + " AND   ABS(Debito_1) = 0 " + Chr(13)
    SQL = SQL + " AND   ABS(Credito_1) = 0 " + Chr(13)
    SQL = SQL + " AND   ABS(Saldo_1) = 0 " + Chr(13)
    SQL = SQL + " AND   ABS(Debito_2) = 0 " + Chr(13)
    SQL = SQL + " AND   ABS(Credito_2) = 0 " + Chr(13)
    SQL = SQL + " AND   ABS(Saldo_2) = 0 " + Chr(13)
    SQL = SQL + " AND   ABS(Debito_3) = 0 " + Chr(13)
    SQL = SQL + " AND   ABS(Credito_3) = 0 " + Chr(13)
    SQL = SQL + " AND   ABS(Saldo_3) = 0 " + Chr(13)
    SQL = SQL + " AND   ABS(Debito_4) = 0 " + Chr(13)
    SQL = SQL + " AND   ABS(Credito_4) = 0 " + Chr(13)
    SQL = SQL + " AND   ABS(Saldo_4) = 0 " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando o Relatório ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    Rpt = "ContBalanceteTri.Rpt"
    '*****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '*****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContBalanceteTri.rpt") Then
        '*************************************************************************************************************************
         Sql_ContBalanceteTri
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Sql_ContBalanceteTri()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "   ContBalanceteTriRel.Empresa," + Chr(13)
    SQL = SQL + "   ContBalanceteTriRel.Classificacao," + Chr(13)
    SQL = SQL + "   ContBalanceteTriRel.Descricao," + Chr(13)
    SQL = SQL + "   ContBalanceteTriRel.Anterior," + Chr(13)
    SQL = SQL + "   ContBalanceteTriRel.Debito_1," + Chr(13)
    SQL = SQL + "   ContBalanceteTriRel.Credito_1," + Chr(13)
    SQL = SQL + "   ContBalanceteTriRel.Saldo_1," + Chr(13)
    SQL = SQL + "   ContBalanceteTriRel.Debito_2," + Chr(13)
    SQL = SQL + "   ContBalanceteTriRel.Credito_2," + Chr(13)
    SQL = SQL + "   ContBalanceteTriRel.Saldo_2," + Chr(13)
    SQL = SQL + "   ContBalanceteTriRel.Debito_3," + Chr(13)
    SQL = SQL + "   ContBalanceteTriRel.Credito_3," + Chr(13)
    SQL = SQL + "   ContBalanceteTriRel.Saldo_3," + Chr(13)
    SQL = SQL + "   ContBalanceteTriRel.Debito_4," + Chr(13)
    SQL = SQL + "   ContBalanceteTriRel.Credito_4," + Chr(13)
    SQL = SQL + "   ContBalanceteTriRel.Saldo_4," + Chr(13)
    SQL = SQL + "   WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "   CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "   CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "   ContPlano.Elementar," + Chr(13)
    SQL = SQL + "   ContPlano.Grupo," + Chr(13)
    SQL = SQL + "   ContPlano.GrupoGeral," + Chr(13)
    SQL = SQL + "   WorkEmpObs.Filtro," + Chr(13)
    SQL = SQL + "   WorkEmpObs.UltPagina" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContBalanceteTriRel ContBalanceteTriRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContPlano ContPlano" + Chr(13)
    SQL = SQL + " WHERE ContBalanceteTriRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContBalanceteTriRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContBalanceteTriRel.Classificacao = ContPlano.Classificacao" + Chr(13)
    SQL = SQL + " AND   ContBalanceteTriRel.Empresa = ContPlano.Empresa" + Chr(13)
    SQL = SQL + " AND   ContBalanceteTriRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    If ChkNivel000.Value = 1 Then
        SQL = SQL + " AND   (ContPlano.Nivel = '000' OR ContPlano.Elementar = 'B')" + Chr(13)
    End If
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContPlano.GrupoGeral ASC," + Chr(13)
    SQL = SQL + "     ContPlano.Grupo ASC" + Chr(13)
End Sub
Private Sub ContBalanceteCumRel()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Me.Caption = "Zerando a Tabela ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObsTipo"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObsTipo" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(100)  " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObsTipo" + Chr(13)
    SQL = SQL + " (Empresa,Filtro)" + Chr(13)
    SQL = SQL + " VALUES ("
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    If OptMes(0).Value = True Then SQL = SQL + MSqlStr("ANUAL") + ")" + Chr(13)
    If OptMes(1).Value = True Then SQL = SQL + MSqlStr("1o.TRIMESTRE") + ")" + Chr(13)
    If OptMes(2).Value = True Then SQL = SQL + MSqlStr("2o.TRIMESTRE") + ")" + Chr(13)
    If OptMes(3).Value = True Then SQL = SQL + MSqlStr("3o.TRIMESTRE") + ")" + Chr(13)
    If OptMes(4).Value = True Then SQL = SQL + MSqlStr("4o.TRIMESTRE") + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " DataBase      DATE          ," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)," + Chr(13)
    SQL = SQL + " UltPagina     NUMBER(4)      " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Filtro = "C.CUSTOS:"
    For A = 0 To ListaAnalise.ListCount - 1
        If ListaAnalise.Selected(A) = True Then
            Filtro = Filtro + Right(ListaAnalise.List(A), 5) + " "
        End If
    Next A
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " (Empresa,DataBase,Filtro,UltPagina)" + Chr(13)
    SQL = SQL + " VALUES ("
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + " " + MSqlDat(TxtData) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr(Left(Replace(Filtro, " )", ")"), 2048)) + "," + Chr(13)
    SQL = SQL + AspTip + CStr(Val(TxtUltPagina) - 1) + AspTip + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContBalanceteCumRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando a Tabela ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContBalanceteCumRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " Classificacao VARCHAR2(13)  ," + Chr(13)
    SQL = SQL + " Descricao     VARCHAR2(50)  ," + Chr(13)
    SQL = SQL + " Elementar     VARCHAR2(1)   ," + Chr(13)
    SQL = SQL + " Anterior      NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Debito        NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Credito       NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Saldo         NUMBER(16,4)   " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContBalanceteCumRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa," + Chr(13)
    SQL = SQL + " P.Classificacao," + Chr(13)
    SQL = SQL + " P.Descricao," + Chr(13)
    SQL = SQL + " P.Elementar," + Chr(13)
    SQL = SQL + " V.Anterior," + Chr(13)
    SQL = SQL + " V.Debito," + Chr(13)
    SQL = SQL + " V.Credito," + Chr(13)
    SQL = SQL + " V.Saldo" + Chr(13)
    SQL = SQL + " FROM ContPlano P," + Chr(13)
    SQL = SQL + "     (" + Chr(13)
    SQL = SQL + "      SELECT Classificacao," + Chr(13)
    SQL = SQL + "      SUM(Anterior)  AS Anterior," + Chr(13)
    SQL = SQL + "      SUM(Debito)    AS Debito," + Chr(13)
    SQL = SQL + "      SUM(Credito)   AS Credito," + Chr(13)
    SQL = SQL + "      SUM (Saldo)    AS Saldo" + Chr(13)
    SQL = SQL + "      FROM (" + Chr(13)
    SQL = SQL + "            SELECT Classificacao," + Chr(13)
    SQL = SQL + "            SUM(SaldoInicial) AS Anterior," + Chr(13)
    SQL = SQL + "            0 AS Debito," + Chr(13)
    SQL = SQL + "            0 AS Credito," + Chr(13)
    SQL = SQL + "            0 AS Saldo" + Chr(13)
    SQL = SQL + "            FROM ContPlanoSaldoCC" + Chr(13)
    SQL = SQL + "            WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    If OptMes(0).Value = True Then SQL = SQL + "            AND MesAno = " + MSqlStr("01" + Format(TblWorkEmp("Data"), "YY")) + Chr(13)
    If OptMes(1).Value = True Then SQL = SQL + "            AND MesAno = " + MSqlStr("01" + Format(TblWorkEmp("Data"), "YY")) + Chr(13)
    If OptMes(2).Value = True Then SQL = SQL + "            AND MesAno = " + MSqlStr("04" + Format(TblWorkEmp("Data"), "YY")) + Chr(13)
    If OptMes(3).Value = True Then SQL = SQL + "            AND MesAno = " + MSqlStr("07" + Format(TblWorkEmp("Data"), "YY")) + Chr(13)
    If OptMes(4).Value = True Then SQL = SQL + "            AND MesAno = " + MSqlStr("10" + Format(TblWorkEmp("Data"), "YY")) + Chr(13)
    SQL = SQL + "            AND Classificacao <> '00000000000-0'" + Chr(13)
    SQL = SQL + "            GROUP BY Classificacao" + Chr(13)
    
    SQL = SQL + "            UNION ALL" + Chr(13)
    
    SQL = SQL + "            SELECT P.Classificacao," + Chr(13)
    SQL = SQL + "            0 AS Anterior," + Chr(13)
    SQL = SQL + "            SUM(C.Valor) AS Debito," + Chr(13)
    SQL = SQL + "            0 AS Credito," + Chr(13)
    SQL = SQL + "            0 AS Saldo" + Chr(13)
    SQL = SQL + "            FROM ContLancamento L,ContPlano P,ContLancamentoCCusto C" + Chr(13)
    SQL = SQL + "            WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "            AND P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "            AND L.Registro = C.Registro" + Chr(13)
    If OptMes(0).Value = True Then SQL = SQL + "            AND L.Data " + MSqlDatBt("01/01/" + Format(TblWorkEmp("Data"), "YYYY"), "31/12/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    If OptMes(1).Value = True Then SQL = SQL + "            AND L.Data " + MSqlDatBt("01/01/" + Format(TblWorkEmp("Data"), "YYYY"), "31/03/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    If OptMes(2).Value = True Then SQL = SQL + "            AND L.Data " + MSqlDatBt("01/04/" + Format(TblWorkEmp("Data"), "YYYY"), "30/06/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    If OptMes(3).Value = True Then SQL = SQL + "            AND L.Data " + MSqlDatBt("01/07/" + Format(TblWorkEmp("Data"), "YYYY"), "30/09/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    If OptMes(4).Value = True Then SQL = SQL + "            AND L.Data " + MSqlDatBt("01/10/" + Format(TblWorkEmp("Data"), "YYYY"), "31/12/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    SQL = SQL + "            AND L.Debite = P.Redutor" + Chr(13)
    SQL = SQL + "            AND L.Lote <> '999999'" + Chr(13)
    SQL = SQL + "            AND C.DC = 'D'" + Chr(13)
    SQL = SQL + "           " + PLstSel("A", ListaAnalise, 5, "R", True, "C.CCusto") + Chr(13)
    SQL = SQL + "            GROUP BY P.Classificacao" + Chr(13)
    
    SQL = SQL + "            UNION ALL" + Chr(13)
    
    SQL = SQL + "            SELECT P.Classificacao," + Chr(13)
    SQL = SQL + "            0 AS Anterior," + Chr(13)
    SQL = SQL + "            0 AS Debito," + Chr(13)
    SQL = SQL + "            SUM(C.Valor) AS Credito," + Chr(13)
    SQL = SQL + "            0 AS Saldo" + Chr(13)
    SQL = SQL + "            FROM ContLancamento L,ContPlano P,ContLancamentoCCusto C" + Chr(13)
    SQL = SQL + "            WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "            AND P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "            AND L.Registro = C.Registro" + Chr(13)
    If OptMes(0).Value = True Then SQL = SQL + "            AND L.Data " + MSqlDatBt("01/01/" + Format(TblWorkEmp("Data"), "YYYY"), "31/12/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    If OptMes(1).Value = True Then SQL = SQL + "            AND L.Data " + MSqlDatBt("01/01/" + Format(TblWorkEmp("Data"), "YYYY"), "31/03/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    If OptMes(2).Value = True Then SQL = SQL + "            AND L.Data " + MSqlDatBt("01/04/" + Format(TblWorkEmp("Data"), "YYYY"), "30/06/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    If OptMes(3).Value = True Then SQL = SQL + "            AND L.Data " + MSqlDatBt("01/07/" + Format(TblWorkEmp("Data"), "YYYY"), "30/09/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    If OptMes(4).Value = True Then SQL = SQL + "            AND L.Data " + MSqlDatBt("01/10/" + Format(TblWorkEmp("Data"), "YYYY"), "31/12/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    SQL = SQL + "            AND L.Credite = P.Redutor" + Chr(13)
    SQL = SQL + "            AND L.Lote <> '999999'" + Chr(13)
    SQL = SQL + "            AND C.DC = 'C'" + Chr(13)
    SQL = SQL + "           " + PLstSel("A", ListaAnalise, 5, "R", True, "C.CCusto") + Chr(13)
    SQL = SQL + "            GROUP BY P.Classificacao" + Chr(13)
    SQL = SQL + "           ) A" + Chr(13)
    SQL = SQL + "      GROUP BY Classificacao" + Chr(13)
    SQL = SQL + "     ) V" + Chr(13)
    SQL = SQL + " WHERE P.Classificacao = V.Classificacao" + Chr(13)
    SQL = SQL + " AND P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND P.Redutor <> '00000-0'"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Preparando Contas Básicas ...": DoEvents
    '****************************************************************************************************************************
    SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_ContBalanceteCumRel " + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " Empresa ," + Chr(13)
    SQL = SQL + " Classificacao ," + Chr(13)
    SQL = SQL + " Descricao ," + Chr(13)
    SQL = SQL + " Elementar ," + Chr(13)
    SQL = SQL + " 0,0,0,0" + Chr(13)
    SQL = SQL + " FROM  ContPlano " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("B") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContBalanceteCumRel "
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Descricao = " + MSqlStr("00000000000-0")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Ajustando Saldos ...": DoEvents
    '****************************************************************************************************************************
    SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContBalanceteCumRel P SET" + Chr(13)
    SQL = SQL + " Anterior  = (SELECT SUM(V.Anterior)  FROM " + "T" + UsuarioCodigo + "_ContBalanceteCumRel V WHERE SUBSTR(V.Classificacao,1,LENGTH(P.Classificacao)) = P.Classificacao AND V.Elementar = 'E')," + Chr(13)
    SQL = SQL + " Debito    = (SELECT SUM(V.Debito)    FROM " + "T" + UsuarioCodigo + "_ContBalanceteCumRel V WHERE SUBSTR(V.Classificacao,1,LENGTH(P.Classificacao)) = P.Classificacao AND V.Elementar = 'E')," + Chr(13)
    SQL = SQL + " Credito   = (SELECT SUM(V.Credito)   FROM " + "T" + UsuarioCodigo + "_ContBalanceteCumRel V WHERE SUBSTR(V.Classificacao,1,LENGTH(P.Classificacao)) = P.Classificacao AND V.Elementar = 'E')" + Chr(13)
    SQL = SQL + " WHERE Elementar = 'B'"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Ajustando Totais ...": DoEvents
    '****************************************************************************************************************************
    SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContBalanceteCumRel SET" + Chr(13)
    SQL = SQL + " Saldo = Anterior - Debito + Credito"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE " + "T" + UsuarioCodigo + "_ContBalanceteCumRel" + Chr(13)
    SQL = SQL + " WHERE ABS(Anterior) = 0 " + Chr(13)
    SQL = SQL + " AND   ABS(Debito) = 0 " + Chr(13)
    SQL = SQL + " AND   ABS(Credito) = 0 " + Chr(13)
    SQL = SQL + " AND   ABS(Saldo) = 0 " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando o Relatório ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    Rpt = "ContBalanceteCum.Rpt"
    '*****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '*****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContBalanceteCum.rpt") Then
        '*************************************************************************************************************************
         Sql_ContBalanceteCum
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Sql_ContBalanceteCum()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     ContBalanceteCumRel.Empresa," + Chr(13)
    SQL = SQL + "     ContBalanceteCumRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContBalanceteCumRel.Descricao," + Chr(13)
    SQL = SQL + "     ContBalanceteCumRel.Anterior," + Chr(13)
    SQL = SQL + "     ContBalanceteCumRel.Debito," + Chr(13)
    SQL = SQL + "     ContBalanceteCumRel.Credito," + Chr(13)
    SQL = SQL + "     ContBalanceteCumRel.Saldo," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     ContPlano.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlano.Descricao," + Chr(13)
    SQL = SQL + "     ContPlano.Elementar," + Chr(13)
    SQL = SQL + "     ContPlano.Grupo," + Chr(13)
    SQL = SQL + "     ContPlano.GrupoGeral," + Chr(13)
    SQL = SQL + "     WorkEmpObs.UltPagina," + Chr(13)
    SQL = SQL + "     WorkEmpObsTipo.Filtro" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContBalanceteCumRel ContBalanceteCumRel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObsTipo WorkEmpObsTipo," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".ContPlano ContPlano" + Chr(13)
    SQL = SQL + " WHERE ContBalanceteCumRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContBalanceteCumRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContBalanceteCumRel.Classificacao = ContPlano.Classificacao" + Chr(13)
    SQL = SQL + " AND   ContBalanceteCumRel.Empresa = ContPlano.Empresa" + Chr(13)
    SQL = SQL + " AND   ContBalanceteCumRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   ContBalanceteCumRel.Empresa = WorkEmpObsTipo.Empresa" + Chr(13)
    If ChkNivel000.Value = 1 Then
        SQL = SQL + " AND   (ContPlano.Nivel = '000' OR ContPlano.Elementar = 'B')" + Chr(13)
    End If
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContPlano.GrupoGeral ASC," + Chr(13)
    SQL = SQL + "     ContPlano.Grupo ASC" + Chr(13)
End Sub
Private Sub ContBalancete()
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroCCusto"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroCCusto" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " CCusto       VARCHAR2(5)  " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    For A = 0 To ListaAnalise.ListCount - 1
        If ListaAnalise.Selected(A) = True Then
            SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_FiltroCCusto  NOLOGGING (CCusto) VALUES (" + AspTip + Right(ListaAnalise.List(A), 5) + AspTip + ")"
            AbreTabela.SqlSELECT (SQL)
        End If
    Next A
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX IX_CCusto ON " + "T" + UsuarioCodigo + "_FiltroCCusto (CCusto) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    CmdImpOk.Enabled = False
    '*****************************************************************************************************************************
    LblDisp = ""
    '*****************************************************************************************************************************
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbInformation, "Atenção"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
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
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " DataBase      DATE          ," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)," + Chr(13)
    SQL = SQL + " UltPagina     NUMBER(4)      " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Filtro = "C.CUSTOS:"
    For A = 0 To ListaAnalise.ListCount - 1
        If ListaAnalise.Selected(A) = True Then
            Filtro = Filtro + Right(ListaAnalise.List(A), 5) + " "
        End If
    Next A
    '*****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " (Empresa,DataBase,Filtro,UltPagina)" + Chr(13)
    SQL = SQL + " VALUES ("
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + " " + MSqlDat(TxtData) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr(Left(Replace(Filtro, " )", ")"), 2048)) + "," + Chr(13)
    SQL = SQL + AspTip + CStr(Val(TxtUltPagina) - 1) + AspTip + ")"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = "Selecionando Lançamentos ...": DoEvents
    '*****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel " + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Redutor, " + Chr(13)
    SQL = SQL + " Empresa, " + Chr(13)
    SQL = SQL + " MesAno, " + Chr(13)
    SQL = SQL + " SUM(SaldoInicial) AS SaldoInicial, " + Chr(13)
    SQL = SQL + " SUM(Debito) AS Debito, " + Chr(13)
    SQL = SQL + " SUM(Credito) AS Credito, " + Chr(13)
    SQL = SQL + " SUM(SaldoFinal) AS SaldoFinal, " + Chr(13)
    SQL = SQL + " Classificacao, " + Chr(13)
    SQL = SQL + " Elementar  " + Chr(13)
    SQL = SQL + " FROM ContPlanoSaldoCC  " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("E") + Chr(13)
    SQL = SQL + PLstSel("A", ListaAnalise, 5, "R", True, "CCusto") + Chr(13)
    '*****************************************************************************************************************************
    If TxtRed <> "" And OptRed.Value = True Then
        SQL = SQL + " AND   Redutor = " + MSqlStr(TxtRed) + Chr(13)
        GoTo 1998
    ElseIf TxtRed <> "" And OptGru.Value = True Then
        If Len(TxtRed) = 1 Then
            SQL = SQL + " AND   SUBSTR(Classificacao,1,1) = " + MSqlStr(TxtRed) + Chr(13)
        ElseIf Len(TxtRed) = 2 Then
            SQL = SQL + " AND   SUBSTR(Classificacao,1,2) = " + MSqlStr(TxtRed) + Chr(13)
        ElseIf Len(TxtRed) = 4 Then
            SQL = SQL + " AND   SUBSTR(Classificacao,1,4) = " + MSqlStr(TxtRed) + Chr(13)
        ElseIf Len(TxtRed) = 6 Then
            SQL = SQL + " AND   SUBSTR(Classificacao,1,6) = " + MSqlStr(TxtRed) + Chr(13)
        End If
        GoTo 1998
    End If
    '*****************************************************************************************************************************
1998
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " Redutor, " + Chr(13)
    SQL = SQL + " Empresa, " + Chr(13)
    SQL = SQL + " MesAno, " + Chr(13)
    SQL = SQL + " Classificacao, " + Chr(13)
    SQL = SQL + " Elementar  "
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    If ChkZero.Value = 1 Then
        SQL = "DELETE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
        SQL = SQL + " WHERE SaldoFinal = 0 " + Chr(13)
        SQL = SQL + " AND   Elementar = " + MSqlStr("E")
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    Me.Caption = "Analisando Contas Sem Movimento ...": DoEvents
    '*****************************************************************************************************************************
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + " WHERE SaldoInicial = 0 " + Chr(13)
    SQL = SQL + " AND   Debito = 0 " + Chr(13)
    SQL = SQL + " AND   Credito = 0 " + Chr(13)
    SQL = SQL + " AND   SaldoFinal = 0 " + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("E")
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = "Preparando Contas Básicas ...": DoEvents
    '*****************************************************************************************************************************
    SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel (" + Chr(13)
    SQL = SQL + " Redutor ," + Chr(13)
    SQL = SQL + " Classificacao ," + Chr(13)
    SQL = SQL + " Elementar ," + Chr(13)
    SQL = SQL + " Empresa ," + Chr(13)
    SQL = SQL + " MesAno ," + Chr(13)
    SQL = SQL + " SaldoInicial," + Chr(13)
    SQL = SQL + " Debito ," + Chr(13)
    SQL = SQL + " Credito," + Chr(13)
    SQL = SQL + " SaldoFinal )" + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + " SELECT Redutor ,Classificacao,Elementar , Empresa ," + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ",0,0,0,0" + Chr(13)
    SQL = SQL + " FROM  ContPlano " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("B") + Chr(13)
    SQL = SQL + " AND   Classificacao IN(" + Chr(13)
    SQL = SQL + "                  SELECT SUBSTR(Classificacao,1,1)" + Chr(13)
    SQL = SQL + "                  FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + "                  GROUP BY SUBSTR(Classificacao,1,1)" + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT SUBSTR(Classificacao,1,2)" + Chr(13)
    SQL = SQL + "                  FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + "                  GROUP BY SUBSTR(Classificacao,1,2)" + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT SUBSTR(Classificacao,1,4)" + Chr(13)
    SQL = SQL + "                  FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + "                  GROUP BY SUBSTR(Classificacao,1,4)" + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT SUBSTR(Classificacao,1,6)" + Chr(13)
    SQL = SQL + "                  FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + "                  GROUP BY SUBSTR(Classificacao,1,6)" + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
    SQL = SQL + " )"
    '*****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel "
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Redutor = " + MSqlStr("00000-0")
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET"
    SQL = SQL + " Elementar = " + MSqlStr("E") + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Elementar IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = "Totalizando Contas Básicas ...": DoEvents
    '*****************************************************************************************************************************
    SQL = "SELECT Classificacao FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel " + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Elementar = " + MSqlStr("B")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Classif = Trim(TblCons("Classificacao"))
            SQL = "SELECT  SUM(SaldoInicial),SUM(Debito),SUM(Credito),SUM(SaldoFinal) FROM ContPlanoSaldoCC " + Chr(13)
            SQL = SQL + " WHERE Elementar = " + MSqlStr("E") + Chr(13)
            SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(Classif)) + ") = " + MSqlStr(Classif) + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            '*********************************************************************************************************************
            If TxtRed <> "" And OptRed.Value = True Then
                SQL = SQL + " AND   Redutor = " + MSqlStr(TxtRed) + Chr(13)
            ElseIf TxtRed <> "" And OptGru.Value = True Then
                If Len(TxtRed) = 1 Then
                    SQL = SQL + " AND   SUBSTR(Classificacao,1,1) = " + MSqlStr(TxtRed) + Chr(13)
                ElseIf Len(TxtRed) = 2 Then
                    SQL = SQL + " AND   SUBSTR(Classificacao,1,2) = " + MSqlStr(TxtRed) + Chr(13)
                ElseIf Len(TxtRed) = 4 Then
                    SQL = SQL + " AND   SUBSTR(Classificacao,1,4) = " + MSqlStr(TxtRed) + Chr(13)
                ElseIf Len(TxtRed) = 6 Then
                    SQL = SQL + " AND   SUBSTR(Classificacao,1,6) = " + MSqlStr(TxtRed) + Chr(13)
                End If
            End If
            '*********************************************************************************************************************
            SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
            SQL = SQL + PLstSel("A", ListaAnalise, 5, "R", True, "CCusto") + Chr(13)
            Set TblConsTot = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsTot.EOF) Then
                SaldoInicial = 0: If Not (IsNull(TblConsTot(0))) Then SaldoInicial = TblConsTot(0)
                Debito = 0: If Not (IsNull(TblConsTot(1))) Then Debito = TblConsTot(1)
                Credito = 0: If Not (IsNull(TblConsTot(2))) Then Credito = TblConsTot(2)
                SaldoFinal = 0: If Not (IsNull(TblConsTot(3))) Then SaldoFinal = TblConsTot(3)
                '*****************************************************************************************************************
                SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET " + Chr(13)
                SQL = SQL + " SaldoInicial = " + AspTip + MStr(SaldoInicial) + AspTip + "," + Chr(13)
                SQL = SQL + " Debito = " + MSqlNum(Debito) + "," + Chr(13)
                SQL = SQL + " Credito = " + MSqlNum(Credito) + "," + Chr(13)
                SQL = SQL + " SaldoFinal = " + MSqlNum(SaldoFinal) + Chr(13)
                SQL = SQL + " WHERE Classificacao = " + MSqlStr(Classif) + Chr(13)
                SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS  " + Chr(13)
    SQL = SQL + " SELECT * FROM  ContPlano" + Chr(13)
    SQL = SQL + " WHERE (Empresa,Redutor) IN (SELECT Empresa,Redutor FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel)"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = "Criando Indices (Empresa) ...": DoEvents
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX ContPlanoEERD ON " + "T" + UsuarioCodigo + "_ContPlanoRel (SELECT Empresa,Redutor) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = "Criando Indices (Redutor) ...": DoEvents
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX ContPlanoRDEE ON " + "T" + UsuarioCodigo + "_ContPlanoRel (SELECT Redutor,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = "Criando Indices (Classificação  ) ...": DoEvents
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX ContPlanoCLEE ON " + "T" + UsuarioCodigo + "_ContPlanoRel (SELECT Classificacao,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    If InStr(UCase(ListaRelatorio.List(ListaRelatorio.ListIndex)), UCase("Excel")) <> 0 Then
        '*************************************************************************************************************************
        Me.Caption = "Gerando o Arquivo .CSV ...": DoEvents
        '*************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + "      ContPlano.Redutor," + Chr(13)
        SQL = SQL + "      ContPlano.Classificacao," + Chr(13)
        SQL = SQL + "      ContPlano.Descricao," + Chr(13)
        SQL = SQL + "      ContPlano.Elementar," + Chr(13)
        SQL = SQL + "      ContPlano.Grupo," + Chr(13)
        SQL = SQL + "      ContPlano.GrupoGeral," + Chr(13)
        SQL = SQL + "      CASE WHEN length(TRIM(SUBSTR(ContPlano.Contabilidade,7)))<>14" + Chr(13)
        SQL = SQL + "           THEN NULL" + Chr(13)
        SQL = SQL + "           ELSE SUBSTR(ContPlano.Contabilidade,7)" + Chr(13)
        SQL = SQL + "           END  AS CnpjCpf," + Chr(13)
        SQL = SQL + "      ContPlanoSaldoRel.SaldoInicial," + Chr(13)
        SQL = SQL + "      ContPlanoSaldoRel.Debito," + Chr(13)
        SQL = SQL + "      ContPlanoSaldoRel.Credito," + Chr(13)
        SQL = SQL + "      ContPlanoSaldoRel.SaldoFinal" + Chr(13)
        SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoSaldoRel ContPlanoSaldoRel," + Chr(13)
        SQL = SQL + "      " + UsuarioOracle + ".ContPlano ContPlano" + Chr(13)
        SQL = SQL + " WHERE ContPlanoSaldoRel.Redutor = ContPlano.Redutor" + Chr(13)
        SQL = SQL + " AND   ContPlanoSaldoRel.Classificacao = ContPlano.Classificacao" + Chr(13)
        SQL = SQL + " AND   ContPlanoSaldoRel.Empresa = ContPlano.Empresa" + Chr(13)
        SQL = SQL + " AND   ContPlano.Redutor<>'00000-0'" + Chr(13)
        SQL = SQL + " ORDER BY" + Chr(13)
        SQL = SQL + "     ContPlano.GrupoGeral ASC," + Chr(13)
        SQL = SQL + "     ContPlano.Grupo ASC," + Chr(13)
        SQL = SQL + "     ContPlano.Elementar ASC" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Arq = PastaLinner + "Balancete.Csv"
            Open Arq For Output As #1
            Print #1, MChrStr("Redutor"); ";";
            Print #1, MChrStr("Classificacao"); ";";
            Print #1, MChrStr("Descricao"); ";";
            Print #1, MChrStr("Elementar"); ";";
            Print #1, MChrStr("Grupo"); ";";
            Print #1, MChrStr("GrupoGeral"); ";";
            Print #1, MChrStr("CnpjCpf"); ";";
            Print #1, MChrStr("SaldoInicial"); ";";
            Print #1, MChrStr("Debito"); ";";
            Print #1, MChrStr("Credito"); ";";
            Print #1, MChrStr("SaldoFinal")
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, MChrStr(TblCons("Redutor")); ";";
                Print #1, MSqlStr(TblCons("Classificacao")); ";";
                Print #1, MChrStr(TblCons("Descricao")); ";";
                Print #1, MChrStr(TblCons("Elementar")); ";";
                Print #1, MChrStr(TblCons("Grupo")); ";";
                Print #1, MChrStr(TblCons("GrupoGeral")); ";";
                If MNull(TblCons("CnpjCpf")) <> "" Then
                    Print #1, MSqlStr(TblCons("CnpjCpf")); ";";
                Else
                    Print #1, MChrStr(TblCons("CnpjCpf")); ";";
                End If
                Print #1, MChrStr(Trim(PFormat(TblCons("SaldoInicial"), "9999999999#,##"))); ";";
                Print #1, MChrStr(Trim(PFormat(TblCons("Debito"), "9999999999#,##"))); ";";
                Print #1, MChrStr(Trim(PFormat(TblCons("Credito"), "9999999999#,##"))); ";";
                Print #1, MChrStr(Trim(PFormat(TblCons("SaldoFinal"), "9999999999#,##")))
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '*************************************************************************************************************************
        Close
        '*************************************************************************************************************************
        Screen.MousePointer = 0
        '*************************************************************************************************************************
        MsgBox "GERADO ARQUIVO " + Chr(13) + Arq, vbInformation, "Atenção !!!"
        '*************************************************************************************************************************
        RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
        '*************************************************************************************************************************
        Me.Caption = Titulo: DoEvents
        '*************************************************************************************************************************
        Screen.MousePointer = 0
        '*************************************************************************************************************************
        Exit Sub
    End If
    '*****************************************************************************************************************************
    Me.Caption = "Gerando o Relatório ...": DoEvents
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    TxtRed = ""
    TxtRed.Enabled = False
    OptRed.Value = False
    OptGru.Value = False
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    Rpt = "ContBalancete.Rpt"
    '*****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '*****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContBalancete.rpt") Then
        '*************************************************************************************************************************
        Sql_ContBalancete
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
    VincularTudo
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Sql_ContBalancete()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.SaldoInicial," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.Debito," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.Credito," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.SaldoFinal," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlano.Redutor," + Chr(13)
    SQL = SQL + "     ContPlano.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlano.Descricao," + Chr(13)
    SQL = SQL + "     ContPlano.Elementar," + Chr(13)
    SQL = SQL + "     ContPlano.Grupo," + Chr(13)
    SQL = SQL + "     ContPlano.GrupoGeral," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     WorkEmpObs.UltPagina," + Chr(13)
    SQL = SQL + "     WorkEmpPeriodoRel.Periodo," + Chr(13)
    SQL = SQL + "     Cep.Nome," + Chr(13)
    SQL = SQL + "     Cep.Uf" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoSaldoRel ContPlanoSaldoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpPeriodoRel WorkEmpPeriodoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContPlano ContPlano," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep Cep" + Chr(13)
    SQL = SQL + " WHERE ContPlanoSaldoRel.Redutor = ContPlano.Redutor" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Classificacao = ContPlano.Classificacao" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Empresa = ContPlano.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Empresa = WorkEmpPeriodoRel.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " AND   ContPlano.Redutor<>'00000-0'" + Chr(13)
    If ChkNivel000.Value = 1 Then
        SQL = SQL + " AND   (ContPlano.Nivel = '000' OR ContPlano.Elementar = 'B')" + Chr(13)
    End If
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContPlano.GrupoGeral ASC," + Chr(13)
    SQL = SQL + "     ContPlano.Grupo ASC," + Chr(13)
    SQL = SQL + "     ContPlano.Elementar ASC" + Chr(13)
End Sub
Private Sub ContBalancoRel()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroCCusto"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroCCusto" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " CCusto       VARCHAR2(5)  " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    For A = 0 To ListaAnalise.ListCount - 1
        If ListaAnalise.Selected(A) = True Then
            SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_FiltroCCusto  NOLOGGING (CCusto) VALUES (" + AspTip + Right(ListaAnalise.List(A), 5) + AspTip + ")"
            AbreTabela.SqlSELECT (SQL)
        End If
    Next A
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_CCusto ON " + "T" + UsuarioCodigo + "_FiltroCCusto (CCusto) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CmdImpOk.Enabled = False
    '****************************************************************************************************************************

    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbInformation, "Atenção"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Me.Caption = "Zerando a Tabela ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " DataBase      DATE          ," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)," + Chr(13)
    SQL = SQL + " UltPagina     NUMBER(4)      " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Filtro = "C.CUSTOS:"
    For A = 0 To ListaAnalise.ListCount - 1
        If ListaAnalise.Selected(A) = True Then
            Filtro = Filtro + Right(ListaAnalise.List(A), 5) + " "
        End If
    Next A
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " (Empresa,DataBase,Filtro,UltPagina)" + Chr(13)
    SQL = SQL + " VALUES ("
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + " " + MSqlDat(TxtData) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr(Left(Replace(Filtro, " )", ")"), 2048)) + "," + Chr(13)
    SQL = SQL + AspTip + CStr(Val(TxtUltPagina) - 1) + AspTip + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Selecionando Lançamentos ...": DoEvents
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel " + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Redutor, " + Chr(13)
    SQL = SQL + " Empresa, " + Chr(13)
    SQL = SQL + " MesAno, " + Chr(13)
    SQL = SQL + " SUM(SaldoInicial) AS SaldoInicial, " + Chr(13)
    SQL = SQL + " SUM(Debito) AS Debito, " + Chr(13)
    SQL = SQL + " SUM(Credito) AS Credito, " + Chr(13)
    SQL = SQL + " SUM(SaldoFinal) AS SaldoFinal, " + Chr(13)
    SQL = SQL + " Classificacao, " + Chr(13)
    SQL = SQL + " Elementar  " + Chr(13)
    SQL = SQL + " FROM ContPlanoSaldoCC  " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("E") + Chr(13)
    SQL = SQL + PLstSel("A", ListaAnalise, 5, "R", True, "CCusto") + Chr(13)
    '****************************************************************************************************************
    If TxtRed <> "" And OptRed.Value = True Then
        SQL = SQL + " AND   Redutor = " + MSqlStr(TxtRed) + Chr(13)
        GoTo 1998
    ElseIf TxtRed <> "" And OptGru.Value = True Then
        If Len(TxtRed) = 1 Then
           SQL = SQL + " AND   SUBSTR(Classificacao,1,1) = " + MSqlStr(TxtRed) + Chr(13)
        ElseIf Len(TxtRed) = 2 Then
           SQL = SQL + " AND   SUBSTR(Classificacao,1,2) = " + MSqlStr(TxtRed) + Chr(13)
        ElseIf Len(TxtRed) = 4 Then
           SQL = SQL + " AND   SUBSTR(Classificacao,1,4) = " + MSqlStr(TxtRed) + Chr(13)
        ElseIf Len(TxtRed) = 6 Then
           SQL = SQL + " AND   SUBSTR(Classificacao,1,6) = " + MSqlStr(TxtRed) + Chr(13)
        End If
        GoTo 1998
    End If
    '****************************************************************************************************************
1998
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " Redutor, " + Chr(13)
    SQL = SQL + " Empresa, " + Chr(13)
    SQL = SQL + " MesAno, " + Chr(13)
    SQL = SQL + " Classificacao, " + Chr(13)
    SQL = SQL + " Elementar  "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If ChkZero.Value = 1 Then
        SQL = "DELETE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
        SQL = SQL + " WHERE SaldoFinal = 0 " + Chr(13)
        SQL = SQL + " AND   Elementar = " + MSqlStr("E")
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    Me.Caption = "Analisando Contas Sem Movimento ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + " WHERE SaldoInicial = 0 " + Chr(13)
    SQL = SQL + " AND   Debito = 0 " + Chr(13)
    SQL = SQL + " AND   Credito = 0 " + Chr(13)
    SQL = SQL + " AND   SaldoFinal = 0 " + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("E")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Preparando Contas Básicas ...": DoEvents
    '****************************************************************************************************************************
    SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel (" + Chr(13)
    SQL = SQL + " Redutor ," + Chr(13)
    SQL = SQL + " Classificacao ," + Chr(13)
    SQL = SQL + " Elementar ," + Chr(13)
    SQL = SQL + " Empresa ," + Chr(13)
    SQL = SQL + " MesAno ," + Chr(13)
    SQL = SQL + " SaldoInicial," + Chr(13)
    SQL = SQL + " Debito ," + Chr(13)
    SQL = SQL + " Credito," + Chr(13)
    SQL = SQL + " SaldoFinal )" + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + " SELECT Redutor ,Classificacao,Elementar , Empresa ," + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ",0,0,0,0" + Chr(13)
    SQL = SQL + " FROM  ContPlano " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("B") + Chr(13)
    SQL = SQL + " AND   Classificacao IN(" + Chr(13)
    SQL = SQL + "                  SELECT SUBSTR(Classificacao,1,1)" + Chr(13)
    SQL = SQL + "                  FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + "                  GROUP BY SUBSTR(Classificacao,1,1)" + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT SUBSTR(Classificacao,1,2)" + Chr(13)
    SQL = SQL + "                  FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + "                  GROUP BY SUBSTR(Classificacao,1,2)" + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT SUBSTR(Classificacao,1,4)" + Chr(13)
    SQL = SQL + "                  FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + "                  GROUP BY SUBSTR(Classificacao,1,4)" + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT SUBSTR(Classificacao,1,6)" + Chr(13)
    SQL = SQL + "                  FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + "                  GROUP BY SUBSTR(Classificacao,1,6)" + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
    SQL = SQL + " )"
    '****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel "
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Redutor = " + MSqlStr("00000-0")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET"
    SQL = SQL + " Elementar = " + MSqlStr("E") + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Elementar IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Contas Básicas ...": DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT Classificacao FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel " + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Elementar = " + MSqlStr("B")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Classif = Trim(TblCons("Classificacao"))
            SQL = "SELECT  SUM(SaldoInicial),SUM(Debito),SUM(Credito),SUM(SaldoFinal) FROM ContPlanoSaldoCC " + Chr(13)
            SQL = SQL + " WHERE Elementar = " + MSqlStr("E") + Chr(13)
            SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(Classif)) + ") = " + MSqlStr(Classif) + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            '****************************************************************************************************************
            If TxtRed <> "" And OptRed.Value = True Then
                SQL = SQL + " AND   Redutor = " + MSqlStr(TxtRed) + Chr(13)
            ElseIf TxtRed <> "" And OptGru.Value = True Then
                If Len(TxtRed) = 1 Then
                    SQL = SQL + " AND   SUBSTR(Classificacao,1,1) = " + MSqlStr(TxtRed) + Chr(13)
                ElseIf Len(TxtRed) = 2 Then
                    SQL = SQL + " AND   SUBSTR(Classificacao,1,2) = " + MSqlStr(TxtRed) + Chr(13)
                ElseIf Len(TxtRed) = 4 Then
                    SQL = SQL + " AND   SUBSTR(Classificacao,1,4) = " + MSqlStr(TxtRed) + Chr(13)
                ElseIf Len(TxtRed) = 6 Then
                    SQL = SQL + " AND   SUBSTR(Classificacao,1,6) = " + MSqlStr(TxtRed) + Chr(13)
                End If
            End If
            '****************************************************************************************************************
            SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
            SQL = SQL + PLstSel("A", ListaAnalise, 5, "R", True, "CCusto") + Chr(13)
            Set TblConsTot = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsTot.EOF) Then
                SaldoInicial = 0: If Not (IsNull(TblConsTot(0))) Then SaldoInicial = TblConsTot(0)
                Debito = 0: If Not (IsNull(TblConsTot(1))) Then Debito = TblConsTot(1)
                Credito = 0: If Not (IsNull(TblConsTot(2))) Then Credito = TblConsTot(2)
                SaldoFinal = 0: If Not (IsNull(TblConsTot(3))) Then SaldoFinal = TblConsTot(3)
                '****************************************************************************************************************
                SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET " + Chr(13)
                SQL = SQL + " SaldoInicial = " + AspTip + MStr(SaldoInicial) + AspTip + "," + Chr(13)
                SQL = SQL + " Debito = " + MSqlNum(Debito) + "," + Chr(13)
                SQL = SQL + " Credito = " + MSqlNum(Credito) + "," + Chr(13)
                SQL = SQL + " SaldoFinal = " + MSqlNum(SaldoFinal) + Chr(13)
                SQL = SQL + " WHERE Classificacao = " + MSqlStr(Classif) + Chr(13)
                SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS  " + Chr(13)
    SQL = SQL + " SELECT * FROM  ContPlano" + Chr(13)
    SQL = SQL + " WHERE (Empresa,Redutor) IN (SELECT Empresa,Redutor FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (Empresa) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX ContPlanoEERD ON " + "T" + UsuarioCodigo + "_ContPlanoRel (SELECT Empresa,Redutor) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (Redutor) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX ContPlanoRDEE ON " + "T" + UsuarioCodigo + "_ContPlanoRel (SELECT Redutor,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (Classificação  ) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX ContPlanoCLEE ON " + "T" + UsuarioCodigo + "_ContPlanoRel (SELECT Classificacao,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando o Relatório ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    TxtRed = ""
    TxtRed.Enabled = False
    OptRed.Value = False
    OptGru.Value = False
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    Rpt = "ContBalanco.Rpt"
    '*****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '*****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContBalanco.rpt") Then
        '*************************************************************************************************************************
         Sql_ContBalanco
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub ContBalSinteticoRel()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroCCusto"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroCCusto" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " CCusto       VARCHAR2(5)  " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    For A = 0 To ListaAnalise.ListCount - 1
        If ListaAnalise.Selected(A) = True Then
            SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_FiltroCCusto  NOLOGGING (CCusto) VALUES (" + AspTip + Right(ListaAnalise.List(A), 5) + AspTip + ")"
            AbreTabela.SqlSELECT (SQL)
        End If
    Next A
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_CCusto ON " + "T" + UsuarioCodigo + "_FiltroCCusto (CCusto) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CmdImpOk.Enabled = False
    '****************************************************************************************************************************

    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbInformation, "Atenção"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Me.Caption = "Zerando a Tabela ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " DataBase      DATE          ," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)," + Chr(13)
    SQL = SQL + " UltPagina     NUMBER(4)      " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Filtro = "C.CUSTOS:"
    For A = 0 To ListaAnalise.ListCount - 1
        If ListaAnalise.Selected(A) = True Then
            Filtro = Filtro + Right(ListaAnalise.List(A), 5) + " "
        End If
    Next A
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " (Empresa,DataBase,Filtro,UltPagina)" + Chr(13)
    SQL = SQL + " VALUES ("
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + " " + MSqlDat(TxtData) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr(Left(Replace(Filtro, " )", ")"), 2048)) + "," + Chr(13)
    SQL = SQL + AspTip + CStr(Val(TxtUltPagina) - 1) + AspTip + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Selecionando Lançamentos ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Redutor       VARCHAR2(7)   ," + Chr(13)
    SQL = SQL + " Empresa       VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " MesAno        VARCHAR2(4)   ," + Chr(13)
    SQL = SQL + " SaldoInicial  NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Debito        NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Credito       NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " SaldoFinal    NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Classificacao VARCHAR2(13)  ," + Chr(13)
    SQL = SQL + " Elementar     VARCHAR2(1)    " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Redutor, " + Chr(13)
    SQL = SQL + " Empresa, " + Chr(13)
    SQL = SQL + " MesAno, " + Chr(13)
    SQL = SQL + " SUM(SaldoInicial) AS SaldoInicial, " + Chr(13)
    SQL = SQL + " SUM(Debito) AS Debito, " + Chr(13)
    SQL = SQL + " SUM(Credito) AS Credito, " + Chr(13)
    SQL = SQL + " SUM(SaldoFinal) AS SaldoFinal, " + Chr(13)
    SQL = SQL + " Classificacao, " + Chr(13)
    SQL = SQL + " Elementar  " + Chr(13)
    SQL = SQL + " FROM ContPlanoSaldoCC  " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("E") + Chr(13)
    SQL = SQL + PLstSel("A", ListaAnalise, 5, "R", True, "CCusto") + Chr(13)
    '****************************************************************************************************************
    If TxtRed <> "" And OptRed.Value = True Then
        SQL = SQL + " AND   Redutor = " + MSqlStr(TxtRed) + Chr(13)
        GoTo 1998
    ElseIf TxtRed <> "" And OptGru.Value = True Then
        If Len(TxtRed) = 1 Then
           SQL = SQL + " AND   SUBSTR(Classificacao,1,1) = " + MSqlStr(TxtRed) + Chr(13)
        ElseIf Len(TxtRed) = 2 Then
           SQL = SQL + " AND   SUBSTR(Classificacao,1,2) = " + MSqlStr(TxtRed) + Chr(13)
        ElseIf Len(TxtRed) = 4 Then
           SQL = SQL + " AND   SUBSTR(Classificacao,1,4) = " + MSqlStr(TxtRed) + Chr(13)
        ElseIf Len(TxtRed) = 6 Then
           SQL = SQL + " AND   SUBSTR(Classificacao,1,6) = " + MSqlStr(TxtRed) + Chr(13)
        End If
        GoTo 1998
    End If
    '****************************************************************************************************************
1998
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " Redutor, " + Chr(13)
    SQL = SQL + " Empresa, " + Chr(13)
    SQL = SQL + " MesAno, " + Chr(13)
    SQL = SQL + " Classificacao, " + Chr(13)
    SQL = SQL + " Elementar  "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If ChkZero.Value = 1 Then
        SQL = "DELETE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
        SQL = SQL + " WHERE SaldoFinal = 0 " + Chr(13)
        SQL = SQL + " AND   Elementar = " + MSqlStr("E")
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    Me.Caption = "Analisando Contas Sem Movimento ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + " WHERE SaldoInicial = 0 " + Chr(13)
    SQL = SQL + " AND   Debito = 0 " + Chr(13)
    SQL = SQL + " AND   Credito = 0 " + Chr(13)
    SQL = SQL + " AND   SaldoFinal = 0 " + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("E")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Preparando Contas Básicas ...": DoEvents
    '****************************************************************************************************************************
    SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel (" + Chr(13)
    SQL = SQL + " Redutor ," + Chr(13)
    SQL = SQL + " Classificacao ," + Chr(13)
    SQL = SQL + " Elementar ," + Chr(13)
    SQL = SQL + " Empresa ," + Chr(13)
    SQL = SQL + " MesAno ," + Chr(13)
    SQL = SQL + " SaldoInicial," + Chr(13)
    SQL = SQL + " Debito ," + Chr(13)
    SQL = SQL + " Credito," + Chr(13)
    SQL = SQL + " SaldoFinal )" + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + " SELECT Redutor ,Classificacao,Elementar , Empresa ," + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ",0,0,0,0" + Chr(13)
    SQL = SQL + " FROM  ContPlano " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("B") + Chr(13)
    SQL = SQL + " AND   Classificacao IN(" + Chr(13)
    SQL = SQL + "                  SELECT SUBSTR(Classificacao,1,1)" + Chr(13)
    SQL = SQL + "                  FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + "                  GROUP BY SUBSTR(Classificacao,1,1)" + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT SUBSTR(Classificacao,1,2)" + Chr(13)
    SQL = SQL + "                  FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + "                  GROUP BY SUBSTR(Classificacao,1,2)" + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT SUBSTR(Classificacao,1,4)" + Chr(13)
    SQL = SQL + "                  FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + "                  GROUP BY SUBSTR(Classificacao,1,4)" + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT SUBSTR(Classificacao,1,6)" + Chr(13)
    SQL = SQL + "                  FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + "                  GROUP BY SUBSTR(Classificacao,1,6)" + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
    SQL = SQL + " )"
    '****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel "
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Redutor = " + MSqlStr("00000-0")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET"
    SQL = SQL + " Elementar = " + MSqlStr("E") + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Elementar IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Contas Básicas ...": DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT Classificacao FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel " + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Elementar = " + MSqlStr("B")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Classif = Trim(TblCons("Classificacao"))
            SQL = "SELECT  SUM(SaldoInicial),SUM(Debito),SUM(Credito),SUM(SaldoFinal) FROM ContPlanoSaldoCC " + Chr(13)
            SQL = SQL + " WHERE Elementar = " + MSqlStr("E") + Chr(13)
            SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(Classif)) + ") = " + MSqlStr(Classif) + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            '****************************************************************************************************************
            If TxtRed <> "" And OptRed.Value = True Then
                SQL = SQL + " AND   Redutor = " + MSqlStr(TxtRed) + Chr(13)
            ElseIf TxtRed <> "" And OptGru.Value = True Then
                If Len(TxtRed) = 1 Then
                    SQL = SQL + " AND   SUBSTR(Classificacao,1,1) = " + MSqlStr(TxtRed) + Chr(13)
                ElseIf Len(TxtRed) = 2 Then
                    SQL = SQL + " AND   SUBSTR(Classificacao,1,2) = " + MSqlStr(TxtRed) + Chr(13)
                ElseIf Len(TxtRed) = 4 Then
                    SQL = SQL + " AND   SUBSTR(Classificacao,1,4) = " + MSqlStr(TxtRed) + Chr(13)
                ElseIf Len(TxtRed) = 6 Then
                    SQL = SQL + " AND   SUBSTR(Classificacao,1,6) = " + MSqlStr(TxtRed) + Chr(13)
                End If
            End If
            '****************************************************************************************************************
            SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
            SQL = SQL + PLstSel("A", ListaAnalise, 5, "R", True, "CCusto") + Chr(13)
            Set TblConsTot = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsTot.EOF) Then
                SaldoInicial = 0: If Not (IsNull(TblConsTot(0))) Then SaldoInicial = TblConsTot(0)
                Debito = 0: If Not (IsNull(TblConsTot(1))) Then Debito = TblConsTot(1)
                Credito = 0: If Not (IsNull(TblConsTot(2))) Then Credito = TblConsTot(2)
                SaldoFinal = 0: If Not (IsNull(TblConsTot(3))) Then SaldoFinal = TblConsTot(3)
                '****************************************************************************************************************
                SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET " + Chr(13)
                SQL = SQL + " SaldoInicial = " + AspTip + MStr(SaldoInicial) + AspTip + "," + Chr(13)
                SQL = SQL + " Debito = " + MSqlNum(Debito) + "," + Chr(13)
                SQL = SQL + " Credito = " + MSqlNum(Credito) + "," + Chr(13)
                SQL = SQL + " SaldoFinal = " + MSqlNum(SaldoFinal) + Chr(13)
                SQL = SQL + " WHERE Classificacao = " + MSqlStr(Classif) + Chr(13)
                SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS  " + Chr(13)
    SQL = SQL + " SELECT * FROM  ContPlano" + Chr(13)
    SQL = SQL + " WHERE (Empresa,Redutor) IN (SELECT Empresa,Redutor FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (Empresa) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX ContPlanoEERD ON " + "T" + UsuarioCodigo + "_ContPlanoRel (SELECT Empresa,Redutor) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (Redutor) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX ContPlanoRDEE ON " + "T" + UsuarioCodigo + "_ContPlanoRel (SELECT Redutor,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (Classificação  ) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX ContPlanoCLEE ON " + "T" + UsuarioCodigo + "_ContPlanoRel (SELECT Classificacao,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando o Relatório ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    TxtRed = ""
    TxtRed.Enabled = False
    OptRed.Value = False
    OptGru.Value = False
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    Rpt = "ContBalSintetico.Rpt"
    '*****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '*****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContBalSintetico.rpt") Then
        '*************************************************************************************************************************
         Sql_ContBalSintetico
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
    VincularTudo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Sql_ContBalanco()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     ContPlano.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlano.Descricao," + Chr(13)
    SQL = SQL + "     ContPlano.Elementar," + Chr(13)
    SQL = SQL + "     ContPlano.Grupo," + Chr(13)
    SQL = SQL + "     ContPlano.GrupoGeral," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.SaldoFinal," + Chr(13)
    SQL = SQL + "     WorkEmpObs.UltPagina," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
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
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoSaldoRel ContPlanoSaldoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContPlano ContPlano," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE ContPlano.Redutor = ContPlanoSaldoRel.Redutor" + Chr(13)
    SQL = SQL + " AND   ContPlano.Empresa = ContPlanoSaldoRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    If ChkNivel000.Value = 1 Then
        SQL = SQL + " AND   (ContPlano.Nivel = '000' OR ContPlano.Elementar = 'B')" + Chr(13)
    End If
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContPlano.GrupoGeral ASC," + Chr(13)
    SQL = SQL + "     ContPlano.Grupo ASC," + Chr(13)
    SQL = SQL + "     ContPlano.Elementar ASC," + Chr(13)
    SQL = SQL + "     ContPlano.Descricao ASC" + Chr(13)
End Sub
Private Sub Sql_ContBalSintetico()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     ContPlano.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlano.Descricao," + Chr(13)
    SQL = SQL + "     ContPlano.Elementar," + Chr(13)
    SQL = SQL + "     ContPlano.Grupo," + Chr(13)
    SQL = SQL + "     ContPlano.GrupoGeral," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.SaldoFinal," + Chr(13)
    SQL = SQL + "     ContContador.Contabilista," + Chr(13)
    SQL = SQL + "     ContContador.CnpjCpf," + Chr(13)
    SQL = SQL + "     ContContador.Crc," + Chr(13)
    SQL = SQL + "     ContContador.QualIFIcAcao," + Chr(13)
    SQL = SQL + "     ContContador.NomeDiretoR," + Chr(13)
    SQL = SQL + "     ContContador.CpfDiretoR," + Chr(13)
    SQL = SQL + "     ContContador.CrcUf," + Chr(13)
    SQL = SQL + "     ContContador.QualIFIcAcaoDiretoR," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     WorkEmpObs.UltPagina," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     Cep.Nome," + Chr(13)
    SQL = SQL + "     Cep.Uf," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoSaldoRel ContPlanoSaldoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContPlano ContPlano," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContContador ContContador," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep Cep," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE ContPlano.Redutor = ContPlanoSaldoRel.Redutor" + Chr(13)
    SQL = SQL + " AND   ContPlano.Empresa = ContPlanoSaldoRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlano.Empresa = ContContador.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Elementar = 'B'" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContPlano.GrupoGeral ASC," + Chr(13)
    SQL = SQL + "     ContPlano.Grupo ASC," + Chr(13)
    SQL = SQL + "     ContPlano.Elementar ASC," + Chr(13)
    SQL = SQL + "     ContPlano.Descricao ASC" + Chr(13)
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
Private Sub TxtDataMin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin)
    TxtDataMin.BackColor = &H80000016
End Sub
Private Sub TxtDataMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMin_LostFocus()
    MensStatusBar ""
    If Len(TxtDataMin) <> 0 Then
        TxtDataMin = MFormat(TxtDataMin, "##/####")
    End If
    TxtDataMin.BackColor = &H80000005
End Sub
Private Sub TxtDataMax_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDataMax.SelStart = 0
    TxtDataMax.SelLength = Len(TxtDataMax)
    TxtDataMax.BackColor = &H80000016
End Sub
Private Sub TxtDataMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMax_LostFocus()
    MensStatusBar ""
    If Len(TxtDataMax) <> 0 Then
        TxtDataMax = MFormat(TxtDataMax, "##/####")
    End If
    TxtDataMax.BackColor = &H80000005
End Sub

Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub TxtRed_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRed_LostFocus()
    If OptRed.Value = True And TxtRed <> "" Then
        SQL = " SELECT count(*) FROM ContPlano"
        SQL = SQL + " WHERE Redutor = " + MSqlStr(TxtRed) + Chr(13)
        SQL = SQL + "   AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "   AND Elementar = 'E'" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) = 0 Then
            MsgBox "Redutor não encontrado para a Empresa logada ou acesse a Empresa Global e tente novamente.", vbInformation, "Atenção"
            TxtRed.SetFocus
        End If
        Set TblCons = Nothing
    End If
    If OptGru.Value = True And TxtRed <> "" Then
        SQL = " SELECT count(*) FROM ContPlano"
        SQL = SQL + " WHERE Classificacao = " + MSqlStr(TxtRed) + Chr(13)
        SQL = SQL + "   AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "   AND Elementar = 'B'" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) = 0 Then
            MsgBox "Grupo não encontrado para a Empresa logada ou acesse a Empresa Global e tente novamente.", vbInformation, "Atenção"
            TxtRed.SetFocus
        End If
        Set TblCons = Nothing
    End If
End Sub
Private Sub OptGru_Click()
    TxtRed.Enabled = True
    TxtRed.SetFocus
End Sub
Private Sub OptRed_Click()
    TxtRed.Enabled = True
    TxtRed.SetFocus
End Sub
Private Sub CmdContBalanceteII_Click()
    Unload Me
    FrmContBalanceteII.Show
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub



