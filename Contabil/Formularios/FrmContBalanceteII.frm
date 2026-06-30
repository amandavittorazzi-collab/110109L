VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmContBalanceteII 
   BackColor       =   &H8000000D&
   Caption         =   "Balancetes Contábeis"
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
   Icon            =   "FrmContBalanceteII.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11505
   Begin VB.Frame FraDRE 
      Height          =   960
      Left            =   120
      TabIndex        =   22
      Top             =   3720
      Visible         =   0   'False
      Width           =   4395
      Begin Threed.SSOption OptTipo 
         Height          =   285
         Index           =   0
         Left            =   120
         TabIndex        =   23
         Top             =   120
         Width           =   4200
         _Version        =   65536
         _ExtentX        =   7408
         _ExtentY        =   503
         _StockProps     =   78
         Caption         =   "Gerar DRE definitiva (Gravar Resultados)"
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
      End
      Begin Threed.SSOption OptTipo 
         Height          =   285
         Index           =   2
         Left            =   120
         TabIndex        =   24
         Top             =   650
         Width           =   4200
         _Version        =   65536
         _ExtentX        =   7408
         _ExtentY        =   503
         _StockProps     =   78
         Caption         =   "Demonstrativo (Saldos Despesas e Receitas)"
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
      End
      Begin Threed.SSOption OptTipo 
         Height          =   285
         Index           =   1
         Left            =   120
         TabIndex        =   25
         Top             =   380
         Width           =   4200
         _Version        =   65536
         _ExtentX        =   7408
         _ExtentY        =   503
         _StockProps     =   78
         Caption         =   "Demonstrativo (Relatório DRE definitiva)"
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
      End
   End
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
      WindowShowSearchBtn=   -1  'True
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   0
      TabIndex        =   13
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
      Begin VB.CheckBox ChkBalancetePeriodo 
         Caption         =   "&Balancete por Período"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   3
         Top             =   3480
         Width           =   1935
      End
      Begin VB.Frame FraPeriodo 
         Height          =   600
         Left            =   120
         TabIndex        =   19
         Top             =   4560
         Visible         =   0   'False
         Width           =   4395
         Begin VB.TextBox TxtDataInicio 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1665
            MaxLength       =   4
            TabIndex        =   4
            Top             =   200
            Width           =   720
         End
         Begin VB.TextBox TxtDataTermino 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2745
            MaxLength       =   4
            TabIndex        =   5
            Top             =   200
            Width           =   720
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "&Periodo (MMAA) :"
            Height          =   210
            Left            =   120
            TabIndex        =   21
            Top             =   200
            Width           =   1275
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2505
            TabIndex        =   20
            Top             =   200
            Width           =   120
         End
      End
      Begin VB.CheckBox ChkEncerramento 
         Caption         =   "&Desconsiderar Lançamentos de Encerramento nas Contas ( Lote:999999 )"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   340
         Left            =   120
         TabIndex        =   2
         Top             =   3060
         Width           =   4335
      End
      Begin VB.CheckBox ChkMatricial 
         Caption         =   "Formato Texto"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   300
         Left            =   120
         TabIndex        =   1
         Top             =   2760
         Visible         =   0   'False
         Width           =   2115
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
         Left            =   2670
         MaxLength       =   10
         TabIndex        =   6
         Top             =   5220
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
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin Threed.SSFrame FraRelatorio 
         Height          =   2610
         Left            =   150
         TabIndex        =   14
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   120
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   4604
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
            Height          =   2040
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   0
            Top             =   360
            Width           =   4155
         End
      End
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   675
         Left            =   2460
         TabIndex        =   8
         ToolTipText     =   "Sair"
         Top             =   5610
         Width           =   1875
         _Version        =   65536
         _ExtentX        =   3307
         _ExtentY        =   1191
         _StockProps     =   78
         ForeColor       =   -2147483630
         Outline         =   0   'False
         Picture         =   "FrmContBalanceteII.frx":030A
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   675
         Left            =   120
         TabIndex        =   7
         ToolTipText     =   "Imprimir o Relatório"
         Top             =   5610
         Width           =   1875
         _Version        =   65536
         _ExtentX        =   3307
         _ExtentY        =   1191
         _StockProps     =   78
         ForeColor       =   -2147483630
         Outline         =   0   'False
         Picture         =   "FrmContBalanceteII.frx":0624
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   4560
         TabIndex        =   15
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
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   1
            Left            =   5790
            Picture         =   "FrmContBalanceteII.frx":093E
            Style           =   1  'Graphical
            TabIndex        =   10
            ToolTipText     =   "Classificar"
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   3
            Left            =   6450
            Picture         =   "FrmContBalanceteII.frx":1208
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   2
            Left            =   6120
            Picture         =   "FrmContBalanceteII.frx":1AD2
            Style           =   1  'Graphical
            TabIndex        =   11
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
            Height          =   4935
            Left            =   120
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   18
            Top             =   510
            Width           =   6660
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6180
            Picture         =   "FrmContBalanceteII.frx":239C
            Stretch         =   -1  'True
            Top             =   5430
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6390
            Picture         =   "FrmContBalanceteII.frx":2C66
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
            TabIndex        =   9
            Top             =   150
            Width           =   5655
         End
         Begin VB.Label LblDisp 
            Alignment       =   2  'Center
            BackColor       =   &H00E3FDFB&
            BorderStyle     =   1  'Fixed Single
            Height          =   255
            Left            =   120
            TabIndex        =   16
            Top             =   5760
            Width           =   6615
         End
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Próxima Pagina :"
         Height          =   210
         Left            =   750
         TabIndex        =   17
         Top             =   5220
         Width           =   1185
      End
      Begin VB.Image ImageFalse 
         Height          =   480
         Left            =   2100
         Picture         =   "FrmContBalanceteII.frx":3530
         Top             =   5430
         Visible         =   0   'False
         Width           =   480
      End
      Begin VB.Image ImageTrue 
         Height          =   480
         Left            =   2100
         Picture         =   "FrmContBalanceteII.frx":383A
         Top             =   5880
         Visible         =   0   'False
         Width           =   480
      End
   End
End
Attribute VB_Name = "FrmContBalanceteII"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Titulo As String
Dim NomTab  As String
Dim vDre As Boolean
Dim NomeRelatorio As String
Dim ContabilAnaliticoRel As Boolean
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    vDre = False
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    ListaRelatorio_Click
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '****************************************************************************************************************************
    CmdImpOk.Picture = ImageFalse: CmdImpOk.Enabled = False
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    CarregaCCusto
    '****************************************************************************************************************************
    VincularTudo
    '****************************************************************************************************************************
    TxtDataInicio = Format(TblWorkEmp("Data"), "MMYY")
    TxtDataTermino = Format(TblWorkEmp("Data"), "MMYY")
    '****************************************************************************************************************************
    If ApuracaoFechada = True Then
        ChkEncerramento.Enabled = True
    Else
        ChkEncerramento.Enabled = False
    End If
    
    '****************************************************************************************************************************
    TxtUltPagina = "1"
    Screen.MousePointer = 0
    OptTipo(0).Value = False
    OptTipo(1).Value = False
    OptTipo(2).Value = False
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
    LblDisp = ""
    CmdImpOk.Picture = ImageTrue
    CmdImpOk.Enabled = True
    CmdImpOk.SetFocus
    '*************************************************************************************************************************
    Me.Caption = "Balancetes Contábeis ...": DoEvents
    '*************************************************************************************************************************
End Sub
Private Sub ChkMatricial_Click()
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub Relatorios()
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Tit = Left("Titulo" + Space(40), 40) + "NomedoRpt"
    Open Arq For Output As #1
    Print #1, Tit
    Print #1, "Balancete                               ContBalanceteII.Rpt"
    Print #1, "Balanco                                 ContBalancoII.Rpt"
    Close #1
    '****************************************************************************************************************************
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        Rpt = Mid(WW, 41)
        If (ArquivExiste(CaminhoRelatorio + Rpt)) Then
            ListaRelatorio.AddItem (WW)
        End If
    Wend
    Close #1
    '****************************************************************************************************************************
End Sub

Private Sub ChkBalancetePeriodo_Click()
    If ChkBalancetePeriodo.Value = vbChecked Then
        TxtDataInicio = Format(TblWorkEmp("Data"), "MMYY")
        TxtDataTermino = Format(TblWorkEmp("Data"), "MMYY")
        FraPeriodo.Visible = True
    Else
        TxtDataInicio = Format(TblWorkEmp("Data"), "MMYY")
        TxtDataTermino = Format(TblWorkEmp("Data"), "MMYY")
        FraPeriodo.Visible = False
    End If
End Sub
Private Sub ChkEncerramento_Click()
     If ChkEncerramento.Value = vbChecked Then
         ChkBalancetePeriodo.Value = vbUnchecked
         TxtDataInicio = Format(TblWorkEmp("Data"), "MMYY")
         TxtDataTermino = Format(TblWorkEmp("Data"), "MMYY")
         FraPeriodo.Visible = False
     End If
End Sub
Private Sub CalculaSaldo_Lote()
    Dim sUltDia As String
    iAno = Val(Right(TblWorkEmp("Data"), 4))
    iMes = Val(Mid(TblWorkEmp("Data"), 4, 2))
    sUltDia = Day(DateSerial(iAno, iMes + 1, 1) - 1)   ' Ultimo Dia do Mes.
    '****************************************************************************************************************************
    DataInicio = "01" + Right(TblWorkEmp("Data"), 8)
    DataTermino = sUltDia + Right(TblWorkEmp("Data"), 8)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldoCCTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldoCCTmp AS" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " Redutor,Empresa,CCusto,MesAno,Classificacao,Elementar,SaldoInicial,Debito,Credito,SaldoFinal" + Chr(13)
    SQL = SQL + " FROM ContplanoSaldoCC" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
'    SQL = SQL + " AND   MesAno  = " + MSqlStr(Mid(TblWorkEmp("Data"), 4, 2) + Right(TblWorkEmp("Data"), 2)) + Chr(13)
    If ChkBalancetePeriodo.Value = vbChecked Then
        SQL = SQL + " AND Substr(MesAno,3,2) || Substr(MesAno,1,2) BETWEEN " + MSqlStr(Right(Trim(TxtDataInicio), 2) + Left(Trim(TxtDataInicio), 2))
        SQL = SQL + " AND " + MSqlStr(Right(Trim(TxtDataTermino), 2) + Left(Trim(TxtDataTermino), 2)) + Chr(13)
    Else
        SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    End If
    SQL = SQL + " AND   Elementar = " + MSqlStr("E")
    AbreTabela.SqlSELECT (SQL)
    
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (Redutor) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_CONTPLANOSALDOCCTMP_001 ON " + "T" + UsuarioCodigo + "_CONTPLANOSALDOCCTMP (REDUTOR,MESANO,EMPRESA) COMPUTE STATISTICS"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (CCusto) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_CONTPLANOSALDOCCTMP_002 ON " + "T" + UsuarioCodigo + "_CONTPLANOSALDOCCTMP (CCUSTO,MESANO,EMPRESA) COMPUTE STATISTICS"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (Classificação) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_CONTPLANOSALDOCCTMP_003 ON " + "T" + UsuarioCodigo + "_CONTPLANOSALDOCCTMP (CLASSIFICACAO,CCUSTO,MESANO) COMPUTE STATISTICS"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (MesAno) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_CONTPLANOSALDOCCTMP_004 ON " + "T" + UsuarioCodigo + "_CONTPLANOSALDOCCTMP (MESANO,EMPRESA) COMPUTE STATISTICS"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (Redutor) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_CONTPLANOSALDOCCTMP_005 ON " + "T" + UsuarioCodigo + "_CONTPLANOSALDOCCTMP (REDUTOR,EMPRESA,CCUSTO,MESANO) COMPUTE STATISTICS"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
   'MsgBox "CRIAÇÃO NOVOS INDICES ,,,"
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (CCusto) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX  IX_CONTPLANOSALDOCCTMP_007  ON T" + UsuarioCodigo + "_CONTPLANOSALDOCCTMP (CCUSTO)           TABLESPACE INDICES COMPUTE STATISTICS"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (MesAno) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX  IX_CONTPLANOSALDOCCTMP_008  ON T" + UsuarioCodigo + "_CONTPLANOSALDOCCTMP (MESANO)           TABLESPACE INDICES COMPUTE STATISTICS"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (Empresa) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX  IX_CONTPLANOSALDOCCTMP_009  ON T" + UsuarioCodigo + "_CONTPLANOSALDOCCTMP (EMPRESA)          TABLESPACE INDICES COMPUTE STATISTICS"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (Classificacao) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX  IX_CONTPLANOSALDOCCTMP_010  ON T" + UsuarioCodigo + "_CONTPLANOSALDOCCTMP (CLASSIFICACAO)    TABLESPACE INDICES COMPUTE STATISTICS"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (Redutor) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX  IX_CONTPLANOSALDOCCTMP_006  ON T" + UsuarioCodigo + "_CONTPLANOSALDOCCTMP (REDUTOR)          TABLESPACE INDICES COMPUTE STATISTICS"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " ContLancamento.Debite," + Chr(13)
    SQL = SQL + " ContLancamento.Credite," + Chr(13)
    SQL = SQL + " ContLancamento.Valor," + Chr(13)
    SQL = SQL + " ContLancamentoCCusto.CCusto," + Chr(13)
    SQL = SQL + " ContLancamento.Data" + Chr(13)
    SQL = SQL + " FROM ContLancamento," + Chr(13)
    SQL = SQL + "      ContLancamentoCCusto" + Chr(13)
    SQL = SQL + " WHERE ContLancamento.Empresa=ContLancamentoCCusto.Empresa" + Chr(13)
    SQL = SQL + " AND   ContLancamento.Registro=ContLancamentoCCusto.Registro" + Chr(13)
    SQL = SQL + " AND   ContLancamentoCCusto.Sequencia='00001'" + Chr(13)
    SQL = SQL + " AND   ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   ContLancamento.Lote = " + MSqlStr("999999") + Chr(13)
    If ChkBalancetePeriodo.Value = vbChecked Then
        SQL = SQL + " AND   ContLancamento.Data " + MSqlDatBt(MDataPri(TxtDataInicio), MDataUlt(TxtDataTermino))
    Else
        SQL = SQL + " AND   ContLancamento.Data " + MSqlDatBt(DataInicio, DataTermino)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '*******************************************************************************************************************
            SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoCCTmp SET" + Chr(13)
            SQL = SQL + " SaldoFinal = SaldoFinal + " + MSqlNum(TblCons("Valor")) + ", " + Chr(13)
            SQL = SQL + " Debito = Debito - " + MSqlNum(TblCons("Valor"))
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Redutor = " + MSqlStr(TblCons("Debite"))
            SQL = SQL + " AND   CCusto= " + MSqlStr(TblCons("CCusto"))
            If ChkBalancetePeriodo.Value = vbChecked Then
                SQL = SQL + " AND   MesAno= " + MSqlStr(Format(TblCons("Data"), "MMYY"))
            End If
            AbreTabela.SqlSELECT (SQL)
            '*******************************************************************************************************************
            SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoCCTmp SET" + Chr(13)
            SQL = SQL + " SaldoFinal = SaldoFinal - " + MSqlNum(TblCons("Valor")) + ", " + Chr(13)
            SQL = SQL + " Credito = Credito - " + MSqlNum(TblCons("Valor"))
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Redutor = " + MSqlStr(TblCons("Credite"))
            SQL = SQL + " AND   CCusto= " + MSqlStr(TblCons("CCusto"))
            If ChkBalancetePeriodo.Value = vbChecked Then
                SQL = SQL + " AND   MesAno= " + MSqlStr(Format(TblCons("Data"), "MMYY"))
            End If
            AbreTabela.SqlSELECT (SQL)
            '*******************************************************************************************************************
            Set TblConsAp = Nothing
            '*******************************************************************************************************************
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    
    If ChkBalancetePeriodo.Value = vbChecked Then
    
        SQL = " SELECT distinct(MesAno) FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoCCTmp " + Chr(13)
        SQL = SQL + " ORDER BY MesAno "
        
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                MesBase = TblCons("MesAno")
                Me.Caption = UCase("ANALISANDO C.CUSTO : " + MesBase)
                LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
                '************************************************************************
                SQL = " SELECT SUBSTR(Classificacao,1,6) AS Classificacao ,CCusto " + Chr(13)
                SQL = SQL + "       FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoCCTmp" + Chr(13)
                SQL = SQL + "       WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "       AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
                SQL = SQL + "       GROUP BY SUBSTR(Classificacao,1,6),CCusto"
                SQL = SQL + "       ORDER BY SUBSTR(Classificacao,1,6),CCusto"
                Set TblConsCC = AbreTabela.SqlSELECT(SQL): DoEvents
                If Not (TblConsCC.EOF) Then
                    TblConsCC.MoveFirst
                    While Not (TblConsCC.EOF)
                        '****************************************************************
                        Me.Caption = UCase("AJUSTANDO SALDO INICIAL C.CUSTO " + TblConsCC("CCusto") + " : " + MesBase)
                        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
                        '****************************************************************
                        If Left(MesBase, 2) <> "01" Then
                            SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoCCTmp INICIAL SET" + Chr(13)
                            SQL = SQL + " SaldoInicial = NVL((SELECT SaldoFinal " + Chr(13)
                            SQL = SQL + "                     FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoCCTmp FINAL" + Chr(13)
                            SQL = SQL + "                     WHERE FINAL.Redutor = INICIAL.Redutor " + Chr(13)
                            SQL = SQL + "                     AND   FINAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                            SQL = SQL + "                     AND   FINAL.MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
                            SQL = SQL + "                     AND   FINAL.CCusto = " + MSqlStr(TblConsCC("CCusto")) + Chr(13)
                            SQL = SQL + "                     AND   FINAL.Classificacao BETWEEN " + MSqlStr(TblConsCC("Classificacao") + "00000-0") + " AND " + MSqlStr(TblConsCC("Classificacao") + "99999-9") + Chr(13)
                            SQL = SQL + "                     ),0)" + Chr(13)
                            SQL = SQL + " WHERE INICIAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                            SQL = SQL + " AND   INICIAL.MesAno = " + MSqlStr(MesBase) + Chr(13)
                            SQL = SQL + " AND   INICIAL.MesAno = " + MSqlStr(TblConsCC("CCusto")) + Chr(13)
                            SQL = SQL + " AND   NVL(SaldoInicial,0) <> NVL((SELECT SaldoFinal " + Chr(13)
                            SQL = SQL + "                                   FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoCCTmp FINAL" + Chr(13)
                            SQL = SQL + "                                   WHERE FINAL.Redutor = INICIAL.Redutor " + Chr(13)
                            SQL = SQL + "                                   AND   FINAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                            SQL = SQL + "                                   AND   FINAL.MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
                            SQL = SQL + "                                   AND   FINAL.CCusto = " + MSqlStr(TblConsCC("CCusto")) + Chr(13)
                            SQL = SQL + "                                   AND   FINAL.Classificacao BETWEEN " + MSqlStr(TblConsCC("Classificacao") + "00000-0") + " AND " + MSqlStr(TblConsCC("Classificacao") + "99999-9") + Chr(13)
                            SQL = SQL + "                                   ),0)" + Chr(13)
                            AbreTabela.SqlSELECT (SQL)
                        End If
                        '****************************************************************
                       'Me.Caption = UCase("AJUSTANDO SALDO FINAL C.CUSTO " + TblConsCC("CCusto") + " : " + MesBase)
                        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
                        '****************************************************************
                        SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoCCTmp SET " + Chr(13)
                        SQL = SQL + " SaldoFinal = NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) " + Chr(13)
                        SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                        SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
                        SQL = SQL + " AND   CCusto = " + MSqlStr(TblConsCC("CCusto")) + Chr(13)
                        SQL = SQL + " AND   Classificacao BETWEEN " + MSqlStr(TblConsCC("Classificacao") + "00000-0") + " AND " + MSqlStr(TblConsCC("Classificacao") + "99999-9") + Chr(13)
                        SQL = SQL + " AND   NVL(SaldoFinal,0) <> NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) "
                        AbreTabela.SqlSELECT (SQL)
                        '****************************************************************
                        TblConsCC.MoveNext
                    Wend
                End If
                Set TblConsCC = Nothing: DoEvents
                TblCons.MoveNext
            Wend
        End If
    End If
End Sub
Private Sub ListaRelatorio_Click()
    If ListaRelatorio.List(ListaRelatorio.ListIndex) = "" Then Exit Sub
    LblDisp.Caption = ListaRelatorio.List(ListaRelatorio.ListIndex)
    If InStr(Mid(UCase(ListaRelatorio.List(ListaRelatorio.ListIndex)), 41), "CONTBALANCO") <> 0 Or InStr(Mid(UCase(ListaRelatorio.List(ListaRelatorio.ListIndex)), 41), "CONTBALANCETEANAA4") <> 0 Then
       ContabilAnaliticoRel = True
    Else
        ContabilAnaliticoRel = False
    End If
    If ApuracaoFechada = False Then
        ChkEncerramento.Value = vbUnchecked
        ChkEncerramento.Enabled = False
    Else
        ChkEncerramento.Enabled = True
    End If
    
    If InStr(Mid(UCase(ListaRelatorio.List(ListaRelatorio.ListIndex)), 41), "CONTBALANCETE") <> 0 Then
       'ChkBalancetePeriodo.Value = vbUnchecked
        ChkBalancetePeriodo.Enabled = True
    Else
       'ChkBalancetePeriodo.Enabled = False
    End If
    
    If Mid(UCase(ListaRelatorio.List(ListaRelatorio.ListIndex)), 41, 20) = UCase("ContBalancoResultado") Then
        If VerificaDRE(TblWorkEmp("Empresa"), Format(TblWorkEmp("Data"), "MMYY")) = True Then
            OptTipo(0).Enabled = False
            OptTipo(1).Enabled = True
            OptTipo(1).Value = True
        Else
            For i = 0 To 2
                OptTipo(i).Value = False
            Next
            OptTipo(0).Enabled = True
            OptTipo(1).Enabled = False
        End If
        FraDRE.Visible = True
        vDre = True
    Else
        FraDRE.Visible = False
        vDre = False
    End If
    
End Sub
'*********************************************************************************************************************************
'************************************************** CCUSTO ***********************************************************************
'*********************************************************************************************************************************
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
            CmdImpOk.Picture = ImageFalse
        End If
        ListaAnalise.Visible = True
        DoEvents
        Exit Sub
    End If
    If Index = 3 Then
        LblDisp = ""
        CmdImpOk.Picture = ImageTrue
        CmdImpOk.Enabled = True
        CmdImpOk.SetFocus
    End If
End Sub
Private Sub ListaAnalise_Click()
    If CmdLista(2).ToolTipText = "" Then Exit Sub
    LblDisp = Trim(Left(ListaAnalise.List(ListaAnalise.ListIndex), 100))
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
        CmdImpOk.Picture = ImageFalse
    End If
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpPeriodoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpPeriodoRel AS " + Chr(13)
    SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + " AS EMPRESA,'PERIODO : " + Format(MDataPri(TxtDataInicio), "DD/MM/YYYY") + " A " + Format(MDataUlt(TxtDataTermino), "DD/MM/YYYY") + "' AS PERIODO FROM DUAL"
    AbreTabela.SqlSELECT (SQL)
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
       SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_FiltroCCusto  NOLOGGING (CCusto) VALUES (" + AspTip + Right(ListaAnalise.List(A), 5) + AspTip + ")"
       AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_CCusto ON " + "T" + UsuarioCodigo + "_FiltroCCusto (CCusto) COMPUTE STATISTICS"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CmdImpOk.Picture = ImageTrue: CmdImpOk.Enabled = True
    '****************************************************************************************************************************

    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbInformation, "Atenção"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    NomeRelatorio = ""
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    If ChkEncerramento.Value = vbUnchecked Then: NomTab = "ContPlanoSaldoCC "
    If ChkEncerramento.Value = vbChecked Then: NomTab = "T" + UsuarioCodigo + "_ContPlanoSaldoCCTmp "
    If ChkEncerramento.Value = vbChecked Then: CalculaSaldo_Lote
    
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
    SQL = SQL + " Periodo       VARCHAR2(200) ," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)," + Chr(13)
    SQL = SQL + " UltPagina     NUMBER(4)      " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Filtro = "C.CUSTOS:"
    For A = 0 To ListaAnalise.ListCount - 1
        Filtro = Filtro + Right(ListaAnalise.List(A), 5) + " "
    Next A
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " (Empresa,DataBase,Periodo,Filtro,UltPagina)" + Chr(13)
    SQL = SQL + " VALUES ("
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + " " + MSqlDat(TxtData) + "," + Chr(13)
    If ChkBalancetePeriodo.Value = vbChecked Then
        SQL = SQL + MSqlStr(" PERIODO(MES/ANO): " + Left(TxtDataInicio, 2) + "/" + Right(TxtDataInicio, 2) + " a " + Left(TxtDataTermino, 2) + "/" + Right(TxtDataTermino, 2)) + "," + Chr(13)
    Else
        SQL = SQL + " " + MSqlDat(TxtData) + "," + Chr(13)
    End If
    SQL = SQL + " " + AspTip + Left(Replace(Filtro, " )", ")"), 2048) + AspTip + "," + Chr(13)
    SQL = SQL + AspTip + CStr(Val(TxtUltPagina) - 1) + AspTip + ")"
    AbreTabela.SqlSELECT (SQL)
    
    If vDre = True Then
        If OptTipo(1).Value = True Then
            GeraDRE
            GoTo 1000
        End If
    End If
    '****************************************************************************************************************************
    Me.Caption = "Selecionando Lançamentos ...": DoEvents
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel " + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Redutor, " + Chr(13)
    SQL = SQL + " Empresa, " + Chr(13)
    If ChkBalancetePeriodo.Value = vbChecked Then
        SQL = SQL + " (Select SUM(SaldoInicial) FROM " + NomTab + " CC WHERE CC.Empresa=C.Empresa " + Chr(13)
        SQL = SQL + " AND CC.Redutor=C.Redutor AND CC.Classificacao=C.Classificacao AND CC.MesAno =" + MSqlStr(TxtDataInicio) + Chr(13)
        SQL = SQL + PLstSel("A", ListaAnalise, 5, "R", True, "CCusto") + Chr(13)
        SQL = SQL + " GROUP BY CC.Redutor,CC.Empresa,CC.MesAno,CC.Classificacao) As SaldoInicial," + Chr(13)
    Else
        SQL = SQL + " MesAno, " + Chr(13)
        SQL = SQL + " SUM(SaldoInicial) AS SaldoInicial, " + Chr(13)
    End If
    SQL = SQL + " SUM(Debito) AS Debito, " + Chr(13)
    SQL = SQL + " SUM(Credito) AS Credito, " + Chr(13)
    If ChkBalancetePeriodo.Value = vbChecked Then
        SQL = SQL + " (Select SUM(SaldoFinal) FROM " + NomTab + " CC WHERE CC.Empresa=C.Empresa " + Chr(13)
        SQL = SQL + " AND CC.Redutor=C.Redutor AND CC.Classificacao=C.Classificacao AND CC.MesAno =" + MSqlStr(TxtDataTermino) + Chr(13)
        SQL = SQL + PLstSel("A", ListaAnalise, 5, "R", True, "CCusto") + Chr(13)
        SQL = SQL + " GROUP BY CC.Redutor,CC.Empresa,CC.MesAno,CC.Classificacao) As SaldoFinal," + Chr(13)
    Else
        SQL = SQL + " SUM(SaldoFinal) AS SaldoFinal, " + Chr(13)
    End If
    SQL = SQL + " Classificacao, " + Chr(13)
    SQL = SQL + " Elementar  " + Chr(13)
    SQL = SQL + " FROM " + NomTab + " C" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    If ChkBalancetePeriodo.Value = vbChecked Then
        SQL = SQL + " AND Substr(MesAno,3,2) || Substr(MesAno,1,2) BETWEEN " + MSqlStr(Right(Trim(TxtDataInicio), 2) + Left(Trim(TxtDataInicio), 2))
        SQL = SQL + " AND " + MSqlStr(Right(Trim(TxtDataTermino), 2) + Left(Trim(TxtDataTermino), 2)) + Chr(13)
    Else
        SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    End If
    SQL = SQL + " AND   Elementar = " + MSqlStr("E") + Chr(13)
    SQL = SQL + PLstSel("A", ListaAnalise, 5, "R", True, "CCusto") + Chr(13)
    If ContabilAnaliticoRel = False Then
        SQL = SQL + " AND   NOT Exists (SELECT Redutor FROM ContPlano WHERE ContPlano.Empresa="
        SQL = SQL + "C.Empresa AND ContPlano.Redutor=" + "C.Redutor AND Nivel <> '000')" + Chr(13)
    End If
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " Redutor, " + Chr(13)
    SQL = SQL + " Empresa, " + Chr(13)
    If ChkBalancetePeriodo.Value = vbUnchecked Then
        SQL = SQL + " MesAno, " + Chr(13)
    End If
    SQL = SQL + " Classificacao, " + Chr(13)
    SQL = SQL + " Elementar  "
    AbreTabela.SqlSELECT (SQL)
    If ContabilAnaliticoRel = False Then
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel                                       " + Chr(13)
        SQL = SQL + "          SELECT                                                                     " + Chr(13)
        SQL = SQL + "          PL.REDUTOR                    AS REDUTOR                                   " + Chr(13)
        SQL = SQL + "         ,CC.EMPRESA                    AS EMPRESA                                   " + Chr(13)
        If ChkBalancetePeriodo.Value = vbUnchecked Then
            SQL = SQL + "     ,CC.MESANO                     AS MESANO                                    " + Chr(13)
        End If
        SQL = SQL + "         ,SUM(CC.SALDOINICIAL)          AS SD_INICIAL                                " + Chr(13)
        SQL = SQL + "         ,SUM(CC.DEBITO)                AS DEBITO                                    " + Chr(13)
        SQL = SQL + "         ,SUM(CC.CREDITO)               AS CREDITO                                   " + Chr(13)
        SQL = SQL + "         ,SUM(CC.SALDOFINAL)            AS SD_FINAL                                  " + Chr(13)


        SQL = SQL + "         ,PL.CLASSIFICACAO||PL.REDUTOR  AS CLASSIFICACAO                             " + Chr(13)
        SQL = SQL + "         ,'E'                                                                        " + Chr(13)
        SQL = SQL + "    FROM                                                                             " + Chr(13)
        SQL = SQL + "    (                                                                                " + Chr(13)
        SQL = SQL + "    SELECT                                                                           " + Chr(13)
        SQL = SQL + "           CT.EMPRESA                                                                " + Chr(13)
        SQL = SQL + "          ,CT.CLASSIFICACAO                                                          " + Chr(13)
        SQL = SQL + "          ,CT.REDUTOR                                                                " + Chr(13)
        SQL = SQL + "          ,CT.MESANO                                                                 " + Chr(13)
        SQL = SQL + "          ,CT.CCUSTO                                                                 " + Chr(13)
        If ChkBalancetePeriodo.Value = vbChecked Then
            SQL = SQL + "          ,(SELECT  SUM(A.SALDOINICIAL) FROM " + NomTab + " A, CONTPLANO B       " + Chr(13)
            SQL = SQL + "       WHERE                                                                     " + Chr(13)
            SQL = SQL + "       A.REDUTOR = B.REDUTOR                                                     " + Chr(13)
            SQL = SQL + "       AND B.Nivel         <> '000'                                              " + Chr(13)
            SQL = SQL + "       AND A.EMPRESA       = B.EMPRESA                                           " + Chr(13)
            SQL = SQL + "       AND A.CCUSTO        = CT.CCUSTO                                           " + Chr(13)
            SQL = SQL + "       AND A.MESANO                                   = " + MSqlStr(TxtDataInicio) + Chr(13)
            SQL = SQL + "       AND A.REDUTOR       = CT.REDUTOR                                          " + Chr(13)
            SQL = SQL + "       AND A.CLASSIFICACAO = CT.CLASSIFICACAO                                    " + Chr(13)
            SQL = SQL + "       AND A.EMPRESA       = CT.EMPRESA                                          " + Chr(13)
            SQL = SQL + "       AND A.MESANO        = CT.MESANO                                           " + Chr(13)
            SQL = SQL + "       GROUP BY A.EMPRESA, A.CLASSIFICACAO, A.REDUTOR, A.MESANO) AS SALDOINICIAL " + Chr(13)
        Else
            SQL = SQL + "       ,SUM(CT.SALDOINICIAL)  AS SALDOINICIAL                                    " + Chr(13)
        End If
        SQL = SQL + "          ,SUM(CT.DEBITO)        AS DEBITO                                           " + Chr(13)
        SQL = SQL + "          ,SUM(CT.CREDITO)       AS CREDITO                                          " + Chr(13)
        If ChkBalancetePeriodo.Value = vbChecked Then
            SQL = SQL + "      ,(SELECT  SUM(A.SALDOFINAL) FROM " + NomTab + " A, CONTPLANO B             " + Chr(13)
            SQL = SQL + "    WHERE                                                                        " + Chr(13)
            SQL = SQL + "    A.REDUTOR = B.REDUTOR                                                        " + Chr(13)
            SQL = SQL + "    AND B.Nivel         <> '000'                                                 " + Chr(13)
            SQL = SQL + "    AND A.EMPRESA       = B.EMPRESA                                              " + Chr(13)
            SQL = SQL + "    AND A.CCUSTO        = CT.CCUSTO                                           " + Chr(13)
            SQL = SQL + "    AND A.MESANO                                     = " + MSqlStr(TxtDataTermino) + Chr(13)
            SQL = SQL + "    AND A.REDUTOR       = CT.REDUTOR                                             " + Chr(13)
            SQL = SQL + "    AND A.CLASSIFICACAO = CT.CLASSIFICACAO                                       " + Chr(13)
            SQL = SQL + "    AND A.EMPRESA       = CT.EMPRESA                                             " + Chr(13)
            SQL = SQL + "    AND A.MESANO        = CT.MESANO                                              " + Chr(13)
            SQL = SQL + "    GROUP BY A.EMPRESA, A.CLASSIFICACAO, A.REDUTOR, A.MESANO)  AS SALDOFINAL     " + Chr(13)
        Else
            SQL = SQL + "    ,SUM(CT.SALDOFINAL)    AS SALDOFINAL                                         " + Chr(13)
        End If
        SQL = SQL + "    FROM                                                                             " + Chr(13)
        SQL = SQL + NomTab + " CT                                                                         " + Chr(13)
        SQL = SQL + "          ,CONTPLANO        CP                                                       " + Chr(13)
        SQL = SQL + "    WHERE                                                                            " + Chr(13)
        SQL = SQL + "            CT.REDUTOR       = CP.REDUTOR                                            " + Chr(13)
        SQL = SQL + "        AND CP.Nivel         <> '000'                                                " + Chr(13)
        SQL = SQL + "        AND CT.EMPRESA       = CP.EMPRESA                                            " + Chr(13)
        SQL = SQL + PLstSel("A", ListaAnalise, 5, "R", True, "CT.CCusto") + Chr(13)
        SQL = SQL + "    GROUP BY                                                                         " + Chr(13)
        SQL = SQL + "         CT.EMPRESA                                                                  " + Chr(13)
        SQL = SQL + "        ,CT.CLASSIFICACAO                                                            " + Chr(13)
        SQL = SQL + "        ,CT.REDUTOR                                                                  " + Chr(13)
        SQL = SQL + "        ,CT.MESANO                                                                   " + Chr(13)
        SQL = SQL + "        ,CT.CCUSTO                                                                   " + Chr(13)
        SQL = SQL + "    )                  CC                                                            " + Chr(13)
        SQL = SQL + "            ,CONTPLANO PL                                                            " + Chr(13)
        SQL = SQL + "    WHERE                                                                            " + Chr(13)
        SQL = SQL + "           PL.EMPRESA                 = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "      AND  LENGTH(PL.CLASSIFICACAO)   = 6                                            " + Chr(13)
        SQL = SQL + "      AND  PL.CLASSIFICACAO           = SUBSTR(CC.CLASSIFICACAO,1,6)                 " + Chr(13)
        If ChkBalancetePeriodo.Value = vbChecked Then
            SQL = SQL + "  AND SUBSTR(CC.MESANO,3,2) || SUBSTR(CC.MESANO,1,2) BETWEEN " + MSqlStr(Right(Trim(TxtDataInicio), 2) + Left(Trim(TxtDataInicio), 2))
            SQL = SQL + "  AND " + MSqlStr(Right(Trim(TxtDataTermino), 2) + Left(Trim(TxtDataTermino), 2)) + Chr(13)
        Else
            SQL = SQL + "    AND  CC.MESANO                = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        End If
        SQL = SQL + "      AND  CC.EMPRESA                 = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "    GROUP BY                                                                         " + Chr(13)
        SQL = SQL + "           CC.EMPRESA                                                                " + Chr(13)
        If ChkBalancetePeriodo.Value = vbUnchecked Then
            SQL = SQL + "          ,CC.MESANO                                                             " + Chr(13)
        End If
        SQL = SQL + "          ,PL.REDUTOR                                                                " + Chr(13)
        SQL = SQL + "          ,PL.CLASSIFICACAO                                                          " + Chr(13)
        SQL = SQL + "          ,PL.DESCRICAO                                                              " + Chr(13)
        SQL = SQL + "    ORDER BY                                                                         " + Chr(13)
        SQL = SQL + "           PL.REDUTOR                                                                "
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
    If ChkBalancetePeriodo.Value = vbUnchecked Then
        SQL = SQL + " MesAno ," + Chr(13)
    End If
    SQL = SQL + " SaldoInicial," + Chr(13)
    SQL = SQL + " Debito ," + Chr(13)
    SQL = SQL + " Credito," + Chr(13)
    SQL = SQL + " SaldoFinal )" + Chr(13)
    SQL = SQL + " (" + Chr(13)
    If ChkBalancetePeriodo.Value = vbUnchecked Then
        SQL = SQL + " SELECT Redutor ,Classificacao,Elementar , Empresa ," + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ",0,0,0,0" + Chr(13)
    Else
        SQL = SQL + " SELECT Redutor ,Classificacao,Elementar , Empresa " + ",0,0,0,0" + Chr(13)
    End If
    SQL = SQL + " FROM  ContPlano " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("B") + Chr(13)
    If ContabilAnaliticoRel = False Then
        SQL = SQL + " AND   NOT Exists (SELECT Redutor FROM ContPlano B WHERE B.Empresa="
        SQL = SQL + "ContPlano.Empresa AND B.Redutor=ContPlano.Redutor AND B.Nivel <> '000')" + Chr(13)
    End If
    SQL = SQL + " AND   Classificacao IN(" + Chr(13)
    SQL = SQL + "                  SELECT SUBSTR(Classificacao,1,1)" + Chr(13)
    SQL = SQL + "                  FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + "                  GROUP BY SUBSTR(Classificacao,1,1)" + Chr(13)
    SQL = SQL + "                  UNION" + Chr(13)
    SQL = SQL + "                  SELECT SUBSTR(Classificacao,1,2)" + Chr(13)
    SQL = SQL + "                  FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + "                  GROUP BY SUBSTR(Classificacao,1,2)" + Chr(13)
    SQL = SQL + "                  UNION" + Chr(13)
    SQL = SQL + "                  SELECT SUBSTR(Classificacao,1,4)" + Chr(13)
    SQL = SQL + "                  FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + "                  GROUP BY SUBSTR(Classificacao,1,4)" + Chr(13)
    SQL = SQL + "                  UNION" + Chr(13)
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
            SQL = "SELECT  SUM(SaldoInicial),SUM(Debito),SUM(Credito),SUM(SaldoFinal) FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel " + Chr(13)
            SQL = SQL + " WHERE Elementar = " + MSqlStr("E") + Chr(13)
            SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(Classif)) + ") = " + MSqlStr(Classif)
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
                SQL = SQL + " WHERE Classificacao = " + MSqlStr(Classif)
                AbreTabela.SqlSELECT (SQL)
            End If
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    
    If ChkBalancetePeriodo.Value = vbChecked Then
        SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET"
        SQL = SQL + " SaldoFinal=(SaldoInicial-Debito+Credito) " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " SaldoFinal<>SaldoInicial-Debito+Credito"
        AbreTabela.SqlSELECT (SQL)
    End If
    
1000
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS  " + Chr(13)
    SQL = SQL + " SELECT * FROM  ContPlano" + Chr(13)
    If vDre = True Then
        If OptTipo(1).Value = True Then
            SQL = SQL + " WHERE (Empresa,Redutor) IN (SELECT Empresa,Redutor FROM " + "T" + UsuarioCodigo + "_ContDemonstrativoRel)"
        Else
            SQL = SQL + " WHERE (Empresa,Redutor) IN (SELECT Empresa,Redutor FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel)"
        End If
    Else
        SQL = SQL + " WHERE (Empresa,Redutor) IN (SELECT Empresa,Redutor FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel)"
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (Empresa) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX ContPlanoEERD ON " + "T" + UsuarioCodigo + "_ContPlanoRel (Empresa,Redutor) COMPUTE STATISTICS"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (Redutor) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX ContPlanoRDEE ON " + "T" + UsuarioCodigo + "_ContPlanoRel (Redutor,Empresa) COMPUTE STATISTICS"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices (Classificação  ) ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX ContPlanoCLEE ON " + "T" + UsuarioCodigo + "_ContPlanoRel (Classificacao,Empresa) COMPUTE STATISTICS"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Ajustado Níveis Analíticos ...": DoEvents
    '****************************************************************************************************************************
    If ContabilAnaliticoRel = False Then
        SQL = "SELECT Classificacao,ROWID" + Chr(13)
        SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_ContPlanoRel" + Chr(13)
        SQL = SQL + " WHERE Nivel <> '000'" + Chr(13)
        SQL = SQL + " AND   Elementar = 'E'" + Chr(13)
        Set TblConsAna = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsAna.EOF) Then
            TblConsAna.MoveFirst
            While Not (TblConsAna.EOF)
                Classif = Left(TblConsAna("Classificacao"), 6)
                SQL = "SELECT Descricao" + Chr(13)
                SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_ContPlanoRel" + Chr(13)
                SQL = SQL + " WHERE Elementar = 'B'" + Chr(13)
                SQL = SQL + " AND   Classificacao  = " + MSqlStr(Classif)
                Set TblConsANaOk = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsANaOk.EOF) Then
                    SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContPlanoRel SET " + Chr(13)
                    SQL = SQL + " Classificacao = " + MSqlStr(Classif) + "||'00000-0'," + Chr(13)
                    SQL = SQL + " Descricao = " + MSqlStr(TblConsANaOk("Descricao")) + Chr(13)
                    SQL = SQL + " WHERE ROWID = " + MSqlStr(TblConsAna("ROWID"))
                    AbreTabela.SqlSELECT (SQL)
                End If
                Set TblConsANaOk = Nothing
                TblConsAna.MoveNext
            Wend
        End If
        Set TblConsAna = Nothing
    End If
    
    If vDre = True Then
        If OptTipo(0).Value = True Then
            GeraDRE
        End If
    End If
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldoTotRel"
    AbreTabela.SqlSELECT (SQL)
   '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldoTotRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS  " + Chr(13)
    SQL = SQL + " SELECT * FROM  ContPlanoSaldoRel" + Chr(13)
    SQL = SQL + " WHERE LENGTH(Classificacao) = 1"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando o Relatório ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
     If InStr(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase("ContBalancoII")) <> 0 Then
        ContBalancoIIRel
        '************************************************************************************************************************
        ListaRelatorio_Click
        Screen.MousePointer = 0
        '************************************************************************************************************************
        VincularTudo
        '************************************************************************************************************************
        Exit Sub
    End If
    '****************************************************************************************************************************
     If InStr(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase("ContBalanceteII")) <> 0 Then
        ContBalanceteIIRel
        '************************************************************************************************************************
        ListaRelatorio_Click
        Screen.MousePointer = 0
        '************************************************************************************************************************
        VincularTudo
        '************************************************************************************************************************
        Exit Sub
    End If
    '****************************************************************************************************************************
    VincularTudo
    '****************************************************************************************************************************
End Sub
Private Sub ContBalancoIIRel()
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    Rpt = "ContBalancoII.Rpt"
    '*****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '*****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContBalancoII.rpt") Then
        '*************************************************************************************************************************
        Sql_ContBalancoII
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Sql_ContBalancoII()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     ContPlano.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlano.Descricao," + Chr(13)
    SQL = SQL + "     ContPlano.Elementar," + Chr(13)
    SQL = SQL + "     ContPlano.Grupo," + Chr(13)
    SQL = SQL + "     ContPlano.GrupoGeral," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.SaldoFinal," + Chr(13)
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
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoSaldoRel ContPlanoSaldoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContPlano ContPlano," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE ContPlano.Redutor = ContPlanoSaldoRel.Redutor" + Chr(13)
    SQL = SQL + " AND   ContPlano.Empresa = ContPlanoSaldoRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContPlano.GrupoGeral ASC," + Chr(13)
    SQL = SQL + "     ContPlano.Grupo ASC," + Chr(13)
    SQL = SQL + "     ContPlano.Elementar ASC," + Chr(13)
    SQL = SQL + "     ContPlano.Descricao ASC" + Chr(13)
End Sub
Private Sub ContBalanceteIIRel()
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    Rpt = "ContBalanceteII.Rpt"
    '*****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '*****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContBalanceteII.rpt") Then
        '*************************************************************************************************************************
        Sql_ContBalanceteII
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Sql_ContBalanceteII()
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
    SQL = SQL + "     WorkEmpPeriodoRel.Periodo," + Chr(13)
    SQL = SQL + "     Cep.Nome," + Chr(13)
    SQL = SQL + "     Cep.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoSaldoRel ContPlanoSaldoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpPeriodoRel WorkEmpPeriodoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContPlano ContPlano," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep Cep" + Chr(13)
    SQL = SQL + " WHERE ContPlanoSaldoRel.Redutor = ContPlano.Redutor" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Classificacao = ContPlano.Classificacao" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Empresa = ContPlano.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContPlanoSaldoRel.Empresa = WorkEmpPeriodoRel.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " AND   ContPlano.Redutor<>'00000-0'" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContPlano.GrupoGeral ASC," + Chr(13)
    SQL = SQL + "     ContPlano.Grupo ASC," + Chr(13)
    SQL = SQL + "     CONTPLANO.ELEMENTAR ASC" + Chr(13)
End Sub
Private Sub OptTipo_Click(Index As Integer, Value As Integer)
    If OptTipo(1).Value = True Then
        ChkBalancetePeriodo.Enabled = False
        ChkEncerramento.Enabled = False
        ChkBalancetePeriodo.Value = vbUnchecked
        ChkEncerramento.Value = vbUnchecked
    Else
        ChkBalancetePeriodo.Enabled = True
        ChkEncerramento.Enabled = True
    End If
End Sub

Private Sub TxtDataInicio_GotFocus()
    If TxtEmpresa <> "" And (TxtDataInicio = "" Or Val(TxtDataInicio) = 0) Then
        TxtDataInicio = Format(TblWorkEmp("Data"), "MMYY")
    End If
    TxtDataInicio.SelStart = 0
    TxtDataInicio.SelLength = Len(TxtDataInicio)
    TxtDataInicio.BackColor = &H80000016
End Sub
Private Sub TxtDataInicio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub


Private Sub TxtDataInicio_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub

Private Sub TxtDataInicio_LostFocus()
    TxtDataInicio.BackColor = &H80000005
    If Len(TxtDataInicio) <> 0 Then
        Set Foco = Me.TxtDataInicio
        TxtDataInicio = MFormat(TxtDataInicio, "####")
        DataInicio = MDataPri(TxtDataInicio)
    End If
End Sub
Private Sub TxtDataTermino_GotFocus()
    If TxtEmpresa <> "" And (TxtDataTermino = "" Or Val(TxtDataTermino) = 0) Then
        TxtDataTermino = Format(TblWorkEmp("Data"), "MMYY")
    End If
    TxtDataTermino.SelStart = 0
    TxtDataTermino.SelLength = Len(TxtDataTermino)
    TxtDataTermino.BackColor = &H80000016
End Sub
Private Sub TxtDataTermino_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataTermino_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataTermino_LostFocus()
    TxtDataTermino.BackColor = &H80000005
    If Len(TxtDataTermino) <> 0 Then
        Set Foco = Me.TxtDataTermino
        TxtDataTermino = MFormat(TxtDataTermino, "####")
        DataTermino = MDataUlt(TxtDataTermino)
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
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Function ApuracaoFechada() As Boolean
    '*****************************************************************************************************
    DataInicio = MDataPri(TblWorkEmp("Data"))
    DataTermino = MDataUlt(TblWorkEmp("Data"))
    
    ApuracaoFechada = False
    
    SQL = " SELECT Count (*) " + Chr(13)
    SQL = SQL + " FROM ContLancamento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Lote = " + MSqlStr("999999") + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(DataInicio, DataTermino)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    
    If TblCons(0) <> 0 Then
        ApuracaoFechada = True
    Else
        ApuracaoFechada = False
    End If
    Set TblCons = Nothing
    
    Exit Function
    '******************************************************************************************************
End Function
Public Sub GeraDRE()
    If OptTipo(0).Value = True Then
        SQL = "INSERT INTO ContDemonstrativo (" + Chr(13)
        SQL = SQL + " Redutor, " + Chr(13)
        SQL = SQL + " Empresa, " + Chr(13)
        SQL = SQL + " MesAno, " + Chr(13)
        SQL = SQL + " SaldoInicial, " + Chr(13)
        SQL = SQL + " Debito, " + Chr(13)
        SQL = SQL + " Credito, " + Chr(13)
        SQL = SQL + " SaldoFinal, " + Chr(13)
        SQL = SQL + " Classificacao, " + Chr(13)
        SQL = SQL + " Elementar)" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " Redutor, " + Chr(13)
        SQL = SQL + " Empresa, " + Chr(13)
        If ChkBalancetePeriodo.Value = vbChecked Then
            SQL = SQL + MSqlStr(TxtDataTermino) + " As MesAno, " + Chr(13)
        Else
            SQL = SQL + " MesAno, " + Chr(13)
        End If
        SQL = SQL + " SaldoInicial, " + Chr(13)
        SQL = SQL + " Debito, " + Chr(13)
        SQL = SQL + " Credito, " + Chr(13)
        SQL = SQL + " SaldoFinal, " + Chr(13)
        SQL = SQL + " Classificacao, " + Chr(13)
        SQL = SQL + " Elementar  " + Chr(13)
        SQL = SQL + " FROM ContPlanoSaldoRel  A " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        If ChkBalancetePeriodo.Value = vbUnchecked Then
            SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        End If
        SQL = SQL + " AND   Exists (SELECT 1 FROM ContApuracao B Where  Substr(A.Classificacao,1,1)=B.ContraPartida And A.Empresa=B.Empresa)"
        AbreTabela.SqlSELECT (SQL)
    End If
    
    If OptTipo(0).Value = True Or OptTipo(1).Value = True Then
        '****************************************************************************************************************************
        SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContDemonstrativoRel"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        
        '****************************************************************************************************************************
        Me.Caption = "Selecionando Lançamentos ...": DoEvents
        '****************************************************************************************************************************
        SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_ContDemonstrativoRel " + Chr(13)
        SQL = SQL + " AS " + Chr(13)
        SQL = SQL + " SELECT * FROM ContDemonstrativo A" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        If ChkBalancetePeriodo.Value = vbUnchecked Then
            SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        Else
            SQL = SQL + " AND   MesAno = " + MSqlStr(TxtDataTermino) + Chr(13)
        End If
        SQL = SQL + " AND   Exists (SELECT 1 FROM ContApuracao B Where  Substr(A.Classificacao,1,1)=B.ContraPartida And A.Empresa=B.Empresa)"
        AbreTabela.SqlSELECT (SQL)
        NomeRelatorio = "ContDemonstrativo"
    End If
    
End Sub

Public Function VerificaDRE(pEmpresa As String, pMesAno As String) As Boolean
    Dim vRegitros As Long
    
    VerificaDRE = False
    '************************************************************************************************************************************
    SQL = " SELECT Count(*) AS Registros FROM ContDemonstrativo A" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(pEmpresa) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(pMesAno) + Chr(13)
    SQL = SQL + " AND   Exists (SELECT 1 FROM ContApuracao B Where  Substr(A.Classificacao,1,1)=B.ContraPartida And A.Empresa=B.Empresa)"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    vRegitros = IIf(IsNull(TblCons("Registros")), 0, TblCons("Registros"))
    '************************************************************************************************************************************
    If vRegitros > 0 Then
        VerificaDRE = True
    Else
        VerificaDRE = False
    End If
    
End Function
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    FrmContBalancete.Show
End Sub


