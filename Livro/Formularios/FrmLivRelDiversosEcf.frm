VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivRelDiversosEcf 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatórios Diversos de Livros Fiscais de Saidas - ECF"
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
   Icon            =   "FrmLivRelDiversosEcf.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6350
      Left            =   40
      TabIndex        =   0
      Top             =   0
      Width           =   11445
      _Version        =   65536
      _ExtentX        =   20188
      _ExtentY        =   11201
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
         Left            =   2460
         MaxLength       =   10
         TabIndex        =   43
         Top             =   4380
         Width           =   1200
      End
      Begin VB.Frame Frame1 
         Height          =   6105
         Left            =   4440
         TabIndex        =   9
         Top             =   150
         Width           =   2145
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
            Left            =   45
            Sorted          =   -1  'True
            TabIndex        =   11
            Top             =   465
            Width           =   2055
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
            Height          =   2160
            Left            =   50
            Sorted          =   -1  'True
            TabIndex        =   15
            Top             =   3825
            Width           =   2050
         End
         Begin VB.CommandButton CmdNenhumEmpresa 
            Height          =   350
            Left            =   1080
            Picture         =   "FrmLivRelDiversosEcf.frx":030A
            Style           =   1  'Graphical
            TabIndex        =   13
            Top             =   3135
            Width           =   350
         End
         Begin VB.CommandButton CmdTodosEmpresa 
            Height          =   350
            Left            =   720
            Picture         =   "FrmLivRelDiversosEcf.frx":0894
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   3135
            Width           =   350
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   45
            TabIndex        =   10
            Top             =   210
            Width           =   2055
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   45
            TabIndex        =   14
            Top             =   3570
            Width           =   2055
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   6570
         TabIndex        =   16
         Top             =   150
         Width           =   4815
         _Version        =   65536
         _ExtentX        =   8493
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
         Begin VB.CommandButton CmdNenhumTipoMovimento 
            Height          =   350
            Left            =   2220
            Picture         =   "FrmLivRelDiversosEcf.frx":0E1E
            Style           =   1  'Graphical
            TabIndex        =   26
            Top             =   1980
            Width           =   350
         End
         Begin VB.CommandButton CmdTodosTipoMovimento 
            Height          =   350
            Left            =   2220
            Picture         =   "FrmLivRelDiversosEcf.frx":13A8
            Style           =   1  'Graphical
            TabIndex        =   25
            Top             =   1590
            Width           =   350
         End
         Begin VB.CommandButton CmdTodosCfop 
            Height          =   350
            Left            =   2220
            Picture         =   "FrmLivRelDiversosEcf.frx":1932
            Style           =   1  'Graphical
            TabIndex        =   19
            Top             =   360
            Width           =   350
         End
         Begin VB.CommandButton CmdNenhumCfop 
            Height          =   350
            Left            =   2220
            Picture         =   "FrmLivRelDiversosEcf.frx":1EBC
            Style           =   1  'Graphical
            TabIndex        =   20
            Top             =   750
            Width           =   350
         End
         Begin VB.CommandButton CmdNenhumDecreto 
            Height          =   350
            Left            =   2220
            Picture         =   "FrmLivRelDiversosEcf.frx":2446
            Style           =   1  'Graphical
            TabIndex        =   32
            Top             =   2940
            Width           =   350
         End
         Begin VB.CommandButton CmdTodosDecreto 
            Height          =   350
            Left            =   2220
            Picture         =   "FrmLivRelDiversosEcf.frx":29D0
            Style           =   1  'Graphical
            TabIndex        =   31
            Top             =   2550
            Width           =   350
         End
         Begin VB.ListBox ListaDecreto 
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
            Height          =   690
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   30
            Top             =   2625
            Width           =   2050
         End
         Begin VB.ListBox ListaDecretoSelecionado 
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
            Height          =   690
            Left            =   2610
            Sorted          =   -1  'True
            TabIndex        =   34
            Top             =   2595
            Width           =   2050
         End
         Begin VB.ListBox ListaTipoMovimentoSelecionado 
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
            Height          =   690
            Left            =   2610
            Sorted          =   -1  'True
            TabIndex        =   28
            Top             =   1620
            Width           =   2050
         End
         Begin VB.ListBox ListaTipoMovimento 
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
            Height          =   690
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   24
            Top             =   1650
            Width           =   2050
         End
         Begin VB.ListBox ListaCfopSelecionado 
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
            Left            =   2610
            Sorted          =   -1  'True
            TabIndex        =   22
            Top             =   390
            Width           =   2050
         End
         Begin VB.ListBox ListaCfop 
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
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   18
            Top             =   390
            Width           =   2050
         End
         Begin VB.CommandButton CmdNenhumDestinatario 
            Height          =   350
            Left            =   2340
            Picture         =   "FrmLivRelDiversosEcf.frx":2F5A
            Style           =   1  'Graphical
            TabIndex        =   38
            Top             =   4560
            Width           =   350
         End
         Begin VB.ListBox ListaDestinatarioSelecionado 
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
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   40
            Top             =   5160
            Width           =   4500
         End
         Begin VB.ListBox ListaDestinatario 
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
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   36
            Top             =   3660
            Width           =   4500
         End
         Begin VB.CommandButton CmdTodosDestinatario 
            Height          =   350
            Left            =   1980
            Picture         =   "FrmLivRelDiversosEcf.frx":34E4
            Style           =   1  'Graphical
            TabIndex        =   37
            Top             =   4550
            Width           =   350
         End
         Begin VB.Label Label12 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "DECRETO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   29
            Top             =   2370
            Width           =   2050
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   2610
            TabIndex        =   33
            Top             =   2340
            Width           =   2050
         End
         Begin VB.Label Label11 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   2610
            TabIndex        =   27
            Top             =   1365
            Width           =   2050
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "TIPO MOVIMENTO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   23
            Top             =   1395
            Width           =   2050
         End
         Begin VB.Label Label9 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   2610
            TabIndex        =   21
            Top             =   135
            Width           =   2050
         End
         Begin VB.Label Label8 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "CFOP"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   17
            Top             =   135
            Width           =   2050
         End
         Begin VB.Label Label7 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "DESTINATÁRIO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   35
            Top             =   3420
            Width           =   4500
         End
         Begin VB.Label Label5 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   39
            Top             =   4920
            Width           =   4500
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   9180
         Top             =   5970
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
         Height          =   450
         Left            =   2910
         TabIndex        =   8
         ToolTipText     =   "Sair"
         Top             =   5750
         Width           =   1395
         _Version        =   65536
         _ExtentX        =   2469
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelDiversosEcf.frx":3A6E
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   450
         Left            =   1500
         TabIndex        =   7
         ToolTipText     =   "Imprimir o Relatório"
         Top             =   5750
         Width           =   1395
         _Version        =   65536
         _ExtentX        =   2469
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelDiversosEcf.frx":3D88
      End
      Begin Threed.SSFrame FraData 
         Height          =   600
         Left            =   30
         TabIndex        =   1
         Top             =   5040
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   1058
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
         Begin VB.TextBox TxtDatMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   3
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtDatMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   5
            Top             =   200
            Width           =   1400
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Período  :"
            Height          =   195
            Left            =   240
            TabIndex        =   2
            Top             =   210
            Width           =   705
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2700
            TabIndex        =   4
            Top             =   200
            Width           =   105
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   285
         Left            =   60
         Top             =   4740
         Visible         =   0   'False
         Width           =   4380
         _ExtentX        =   7726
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
         Picture         =   "FrmLivRelDiversosEcf.frx":40A2
         FillStyle       =   1
         CaptionStyle    =   1
      End
      Begin Threed.SSCommand CmdFiltrar 
         Height          =   450
         Left            =   90
         TabIndex        =   6
         ToolTipText     =   "Filtrar Dados"
         Top             =   5750
         Width           =   1395
         _Version        =   65536
         _ExtentX        =   2469
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelDiversosEcf.frx":40BE
      End
      Begin Threed.SSFrame FraRelatorio 
         Height          =   4350
         Left            =   45
         TabIndex        =   41
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   0
         Width           =   4305
         _Version        =   65536
         _ExtentX        =   7594
         _ExtentY        =   7673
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
            Height          =   3855
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   42
            Top             =   360
            Width           =   4035
         End
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "&Próxima Pagina :"
         Height          =   195
         Left            =   660
         TabIndex        =   44
         Top             =   4440
         Width           =   1185
      End
   End
End
Attribute VB_Name = "FrmLivRelDiversosEcf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Codigo As String
Dim Lista As String
Dim RedutorIni As String
Dim RedutorFim As String
Dim Opcao As Integer
Dim TabelaDestinatario As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Termometro.Visible = False
    Me.Show
    '*******************************************
    MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara
    TxtDatMin = MascRet
    '*******************************************************
    For A = 1 To 31
        If Format(CDate(MascRet) + A, "MMYY") <> Format(CDate(MascRet), "MMYY") Then Exit For
        Final = Format(CDate(MascRet) + A, "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = Final: Mascara
    TxtDatMax = MascRet
    '*******************************************************
    If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
        TabelaDestinatario = "CadCliente"
    Else
        TabelaDestinatario = "CadDestinatario"
    End If
    '*******************************************************
    Relatorios
    Me.Show
    '*******************************************************
    Screen.MousePointer = vbHourglass
    '*******************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '*******************************************************
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '*******************************************************
    Screen.MousePointer = 0
    '*******************************************************
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub Relatorios()
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivPagina"
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_LivPagina (Empresa VARCHAR2(2) ,Pagina NUMBER(3))"
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
    For A = 1 To 99
        SQL = "INSERT INTO  " + "T" + UsuarioCodigo + "_LivPagina VALUES(" + MSqlStr(MFormat(A, "##")) + "," + MSqlNum("0") + ")"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '*******************************************************
    TxtUltPagina = "1"
    '*******************************************************
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Tit = Left("Titulo" + Space(40), 40) + "NomedoRpt"
    If Not (ArquivExiste(Arq)) Then
        Open Arq For Output As #1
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
            If (ArquivExiste(CaminhoRelatorio + Rpt + ".Rpt")) Then
                ListaRelatorio.AddItem (Left(UCase(Nome) + Space(40), 40) + UCase(Rpt))
            End If
        End If
    Wend
    Close #1
End Sub
Private Sub ListaRelatorio_Click()
    Me.Caption = Titulo + "         " + ListaRelatorio.List(ListaRelatorio.ListIndex)
    TxtUltPagina = "1"
    '*******************************************************
    SQL = "UPDATE  " + "T" + UsuarioCodigo + "_LivPagina  SET Pagina = " + MSqlStr("0")
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
End Sub
Private Sub CmdImpOK_Click()
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção !!!"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    If ListaDestinatarioSelecionado.ListCount = 0 Then
        MsgBox UCase("Selecione pelo menos um Destinatario"), vbCritical, "Atenção   !!!"
        ListaDestinatario.SetFocus
        Exit Sub
    End If
    '*******************************************************
    Screen.MousePointer = vbHourglass
    '*******************************************************
    Titulo = Me.Caption
    '*******************************************************
    Me.Caption = "Analisando arquivos ..."
    '*******************************************************
    On Error Resume Next
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '*******************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA VARCHAR2(2),"
    SQL = SQL + " PERIODO VARCHAR2(128))"
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs"
        SQL = SQL + " (EMPRESA,PERIODO)"
        SQL = SQL + " VALUES ("
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2)) + ","
        SQL = SQL + MSqlStr(" PERÍODO : " + TxtDatMin + " A " + TxtDatMax) + ")"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '*******************************************************
    On Error Resume Next
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivSaidaRel"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '*******************************************************
    SQL = " CREATE TABLE  " + "T" + UsuarioCodigo + "_LivSaidaRel" + Chr(13)
    SQL = SQL + " NOLOGGING"
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivSaidaTmp" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ("
    For A = 0 To ListaCfopSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR "
        End If
        SQL = SQL + " LivSaidaTmp.Cfop = " + MSqlStr(Left(ListaCfopSelecionado.List(A), 4)) + Chr(13)
    Next A
    SQL = SQL + " ) " + Chr(13)
    '********************************************************************************
    SQL = SQL + " AND ("
    For A = 0 To ListaTipoMovimentoSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR "
        End If
        SQL = SQL + " LivSaidaTmp.TipoMovimento = " + MSqlStr(Left(ListaTipoMovimentoSelecionado.List(A), 3)) + Chr(13)
    Next A
    SQL = SQL + " ) " + Chr(13)
    '********************************************************************************
    SQL = SQL + " AND ("
    For A = 0 To ListaDecretoSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR "
        End If
        SQL = SQL + " LivSaidaTmp.Decreto = " + MSqlStr(Left(ListaDecretoSelecionado.List(A), 4)) + Chr(13)
    Next A
    SQL = SQL + " ) " + Chr(13)
    '********************************************************************************
    SQL = SQL + " AND ("
    For A = 0 To ListaDestinatarioSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR "
        End If
        SQL = SQL + " LivSaidaTmp.Destinatario = " + MSqlStr(Right(ListaDestinatarioSelecionado.List(A), 7)) + Chr(13)
    Next A
    SQL = SQL + " ) " + Chr(13)
    '********************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '*******************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) + ".Rpt"
    '********************************************************************************
    Imprimir.WindowTitle = "Registro de Saidas - " + Titulo
    '********************************************************************************'
    Imprimir.Action = 1
    Me.Caption = Titulo
    Screen.MousePointer = 0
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
Private Sub CmdFiltrar_Click()
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox UCase("Selecione pelo menos uma Empresa"), vbCritical, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '*********************************************************
    SQL = "SELECT  Cnpj,Cep FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    CnpjEmp = TblCons("Cnpj")
    '*********************************************************
    SQL = "SELECT Uf FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
    Set TblConsCep = AbreTabela.SqlSELECT(SQL)
    UF = TblConsCep("UF")
    Set TblConsCep = Nothing
    Set TblCons = Nothing
    '*******************************************************
    SQL = "SELECT Codigo FROM " + TabelaDestinatario + " WHERE CnpjCpf = " + MSqlStr(CnpjEmp)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Destinatario = TblCons("Codigo")
    Set TblCons = Nothing
    '*******************************************************
    ListaCfop.Clear
    ListaCfopSelecionado.Clear
    '*******************************************************
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    '*******************************************************
    ListaDecreto.Clear
    ListaDecretoSelecionado.Clear
    '*******************************************************
    ListaDestinatario.Clear
    ListaDestinatarioSelecionado.Clear
    '*******************************************************
    If TxtDatMin = "" Or TxtDatMax = "" Then
        MsgBox "Verifique datas sem preenchimento ...", vbExclamation, "Atenção   !!!"
        TxtDatMin.SetFocus
        Exit Sub
    End If
    '*******************************************************
    Screen.MousePointer = vbHourglass
    '*******************************************************
    MascTip = "##/##/####": MascCpo = TxtDatMin: Mascara: DatMin = MascRetSql
    MascTip = "##/##/####": MascCpo = TxtDatMax: Mascara: DatMax = MascRetSql
    '*******************************************************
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
    SQL = SQL + " Data BETWEEN " + DatMin + " AND " + DatMax
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Registro IN (SELECT Registro FROM VendaEcfFiscais)"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) = 0 Then
        Screen.MousePointer = 0
        MsgBox "Não existe registro para este Filtro", vbExclamation, "Atenção !!!"
        Unload Me
        Exit Sub
    End If
    '*******************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = TblCons(0) + 1
    '*******************************************************
    SQL = "DELETE LivSaida"
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
    On Error Resume Next
    SQL = "DROP TABLE " + " LivSaidaTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '*******************************************************
    On Error Resume Next
    SQL = "CREATE TABLE " + " LivSaidaTmp  AS SELECT * FROM LivSaida WHERE 1=2"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '*******************************************************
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
    SQL = SQL + " Data BETWEEN " + DatMin + " AND " + DatMax
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Registro IN (SELECT Registro FROM VendaEcfFiscais)"
    SQL = SQL + " ORDER BY Data, Registro " + Chr(13)
    Set TblConsVendaEcf = AbreTabela.SqlSELECT(SQL)
    '*******************************************************
    TblConsVendaEcf.MoveFirst
    '*******************************************************
    While Not (TblConsVendaEcf.EOF)
        '*******************************************************
        Termometro.Value = Termometro.Value + 1: DoEvents
        '*******************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " Aliquota , " + Chr(13)
        SQL = SQL + " IcmsBase + IcmsIsento + IcmsOutras  + IpiCredito AS Contabil " + " ," + Chr(13)
        SQL = SQL + " IcmsBase , " + Chr(13)
        SQL = SQL + " IcmsImposto , " + Chr(13)
        SQL = SQL + " IcmsSt , " + Chr(13)
        SQL = SQL + " IcmsIsento , " + Chr(13)
        SQL = SQL + " IcmsOutras , " + Chr(13)
        SQL = SQL + " IpiBase , " + Chr(13)
        SQL = SQL + " IpiImposto, " + Chr(13)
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
                    '*******************************************************
                    SQL = " SELECT Cfop ,LivrosIcms , LivrosIpi FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TblConsVendaEcfFiscais("TipoMovimento"))
                    Set TblConsTipoMov = AbreTabela.SqlSELECT(SQL)
                    Ok = True
                    If IsNull(TblConsTipoMov("Cfop")) Then Ok = False
                    If Not (IsNull(TblConsTipoMov("Cfop"))) Then
                        If Left(TblConsTipoMov("Cfop"), 1) <> "S" Then Ok = False
                    End If
                    If IsNull(TblConsTipoMov("LivrosIcms")) Then Ok = False
                    '*******************************************************
                    If Ok = True Then
                        SQL = "INSERT INTO " + " LivSaidaTmp (" + Chr(13)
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
                        SQL = SQL + " AliquotaIcms, " + Chr(13)
                        SQL = SQL + " ImpostoIcms, " + Chr(13)
                        SQL = SQL + " IsentasIcms, " + Chr(13)
                        SQL = SQL + " OutrasIcms, " + Chr(13)
                        SQL = SQL + " IcmsST, " + Chr(13)
                        SQL = SQL + " VrIcmsSt, " + Chr(13)
                        SQL = SQL + " Complemento, " + Chr(13)
                        SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                        SQL = SQL + " AliquotaIpi, " + Chr(13)
                        SQL = SQL + " ImpostoIpi, " + Chr(13)
                        SQL = SQL + " IsentasIpi, " + Chr(13)
                        SQL = SQL + " OutrasIpi, " + Chr(13)
                        SQL = SQL + " Observacao) " + Chr(13)
                        SQL = SQL + " VALUES ( " + Chr(13)
                        SQL = SQL + MSqlStr(TblConsVendaEcf("Registro")) + ", " + Chr(13)                   'Registro
                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                  'Empresa
                        SQL = SQL + MSqlStr(TblConsVendaEcf("UsuarioCadastro")) + ", " + Chr(13)             'Usuario
                        SQL = SQL + MSqlStr(TblConsVendaEcf("RegFiscal")) + ", " + Chr(13)              'RegFiscal
                        MascTip = "##/##/####": MascCpo = TblConsVendaEcf("Data"): Mascara
                        SQL = SQL + MascRetSql + ", " + Chr(13)                                                      'DataEmissao
                        SQL = SQL + MSqlStr("MR") + ", " + Chr(13)                                          'Especie
                        SQL = SQL + MSqlStr(TblConsVendaEcf("Inicial")) + ", " + Chr(13)                     'NumeracaoInicial
                        SQL = SQL + MSqlStr(TblConsVendaEcf("Final")) + ", " + Chr(13)                       'NumeracaoFinal
                        SQL = SQL + MSqlStr(TblConsVendaEcf("Ecf")) + ", " + Chr(13)                         'Serie
                        SQL = SQL + MSqlStr(TblConsVendaEcf("Ecf")) + ", " + Chr(13)                         'SubSerie
                        SQL = SQL + MSqlStr(Destinatario) + ", " + Chr(13)                                    'Destinatario
                        SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("TipoMovimento")) + ", " + Chr(13)        'TipoMovimento
                        SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Decreto")) + ", " + Chr(13)              'Decreto
                        SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                          'NaturezaDip
                        SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Cfop")) + ", " + Chr(13)                 'Cfop
                        SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                          'Ciopi
                        Ref = ""
                        SQL = SQL + MSqlStr(Ref) + ", " + Chr(13)                                             'Referencia
                        SQL = SQL + MSqlStr(UF) + ", " + Chr(13)                                              'UF
                        SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Contabil")) + ", " + Chr(13)         'ValorContabil
                        SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsBase")) + ", " + Chr(13)         'BaseCalculoIcms
                        SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Aliquota")) + ", " + Chr(13)         'AliquotaIcms
                        SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsImposto")) + ", " + Chr(13)      'ImpostoIcms
                        SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsIsento")) + ", " + Chr(13)       'IsentasIcms
                        SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsOutras")) + ", " + Chr(13)       'OutrasIcms
                        SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsSt")) + ", " + Chr(13)           'IcmsST
                        SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                    'VrIcmsSt
                        Complemento = 0: If TipoEmpresa = "C" Then Complemento = MVal(TblConsVendaEcfFiscais("IcmsOutras"))
                        SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                    'Complemento
                        SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                    'BaseCalculoIpi
                        SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                    'AliquotaIpi
                        SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                    'ImpostoIpi
                        SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                    'IsentasIpi
                        SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                    'OutrasIpi
                        SQL = SQL + MSqlStr(" ") + ") "                                                       'Observacao
                        AbreTabela.SqlSELECT (SQL)
                    End If
                End If
                TblConsVendaEcfFiscais.MoveNext
            Wend
        End If
        Set TblConsVendaEcfFiscais = Nothing
        TblConsVendaEcf.MoveNext
    Wend
    Set TblConsVendaEcf = Nothing
    '********************************************************************************
    Termometro.Visible = False
    Screen.MousePointer = 0
    CarregaCfop
End Sub
Private Sub CarregaCfop()
    Screen.MousePointer = vbHourglass
    '*******************************************************
    ListaCfop.Clear
    ListaCfopSelecionado.Clear
    '*******************************************************
    SQL = "SELECT Cfop FROM " + " LivSaidaTmp GROUP BY Cfop"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = "SELECT Nome FROM LivCfop "
            SQL = SQL + " WHERE "
            SQL = SQL + " Codigo = " + MSqlStr(TblCons("Cfop"))
            Set TblConsCfop = AbreTabela.SqlSELECT(SQL)
            ListaCfop.AddItem (TblCons("Cfop") + "-" + TblConsCfop("Nome"))
            Set TblConsTipFor = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '*******************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CarregaTipoMovimento()
    Screen.MousePointer = vbHourglass
    '*******************************************************
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    '*******************************************************
    If ListaCfopSelecionado.ListCount = 0 Then GoTo 100
    '*******************************************************
    SQL = "SELECT TipoMovimento FROM " + " LivSaidaTmp"
    SQL = SQL + " WHERE "
    For A = 0 To ListaCfopSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR "
        End If
        SQL = SQL + " Cfop = " + MSqlStr(Left(ListaCfopSelecionado.List(A), 4))
    Next A
    SQL = SQL + " GROUP BY TipoMovimento"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = "SELECT Nome FROM CadTipoMovimento "
            SQL = SQL + " WHERE "
            SQL = SQL + " Codigo = " + MSqlStr(TblCons("TipoMovimento"))
            Set TblConsTipMov = AbreTabela.SqlSELECT(SQL)
            ListaTipoMovimento.AddItem (TblCons("TipoMovimento") + "-" + TblConsTipMov("Nome"))
            Set TblConsTipMov = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '*******************************************************
100
    Screen.MousePointer = 0
End Sub
Private Sub CarregaDecreto()
    Screen.MousePointer = vbHourglass
    '*******************************************************
    ListaDecreto.Clear
    ListaDecretoSelecionado.Clear
    '*******************************************************
    If ListaTipoMovimentoSelecionado.ListCount = 0 Then GoTo 100
    '*******************************************************
    SQL = "SELECT Decreto FROM " + " LivSaidaTmp"
    SQL = SQL + " WHERE ("
    For A = 0 To ListaCfopSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR "
        End If
        SQL = SQL + " Cfop = " + MSqlStr(Left(ListaCfopSelecionado.List(A), 4))
    Next A
    SQL = SQL + " ) AND ("
    For A = 0 To ListaTipoMovimentoSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR "
        End If
        SQL = SQL + " TipoMovimento = " + MSqlStr(Left(ListaTipoMovimentoSelecionado.List(A), 3))
    Next A
    SQL = SQL + " ) "
    SQL = SQL + " GROUP BY Decreto"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = "SELECT Descricao FROM LivDepartamento"
            SQL = SQL + " WHERE "
            SQL = SQL + " Departamento = " + MSqlStr(TblCons("Decreto"))
            Set TblConsDep = AbreTabela.SqlSELECT(SQL)
            ListaDecreto.AddItem (TblCons("Decreto") + "-" + TblConsDep("Descricao"))
            Set TblConsDep = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '*******************************************************
100
    Screen.MousePointer = 0
End Sub
Private Sub CarregaDestinatario()
    Screen.MousePointer = vbHourglass
    '*******************************************************
    ListaDestinatario.Clear
    ListaDestinatarioSelecionado.Clear
    '*******************************************************
    If ListaDecretoSelecionado.ListCount = 0 Then GoTo 100
    '*******************************************************
    SQL = "SELECT Destinatario FROM " + " LivSaidaTmp " + Chr(13)
    SQL = SQL + " WHERE (" + Chr(13)
    For A = 0 To ListaCfopSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR " + Chr(13)
        End If
        SQL = SQL + " Cfop = " + MSqlStr(Left(ListaCfopSelecionado.List(A), 4)) + Chr(13)
    Next A
    SQL = SQL + " ) AND (" + Chr(13)
    For A = 0 To ListaTipoMovimentoSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR " + Chr(13)
        End If
        SQL = SQL + " TipoMovimento = " + MSqlStr(Left(ListaTipoMovimentoSelecionado.List(A), 3)) + Chr(13)
    Next A
    SQL = SQL + " ) AND (" + Chr(13)
    For A = 0 To ListaDecretoSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR " + Chr(13)
        End If
        SQL = SQL + " Decreto = " + MSqlStr(Left(ListaDecretoSelecionado.List(A), 4)) + Chr(13)
    Next A
    SQL = SQL + " ) " + Chr(13)
    SQL = SQL + " GROUP BY Destinatario"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = "SELECT Nome FROM " + TabelaDestinatario + " "
            SQL = SQL + " WHERE "
            SQL = SQL + " Codigo = " + MSqlStr(TblCons("Destinatario"))
            Set TblConsFor = AbreTabela.SqlSELECT(SQL)
            ListaDestinatario.AddItem (Left(TblConsFor("Nome") + Space(31), 31) + " " + TblCons("Destinatario"))
            Set TblConsFor = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '*******************************************************
100
    Screen.MousePointer = 0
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
Private Sub ListaCfop_DblClick()
    Lista = ListaCfop
    If Lista = "" Then Exit Sub
    ListaCfopSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaCfop.ListCount - 1
        If ListaCfop.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaCfop.List(A)
        End If
    Next A
    ListaCfop.Clear
    For A = 1 To AA
        ListaCfop.AddItem (Cpo(A))
    Next A
    CarregaTipoMovimento
    CarregaDecreto
    CarregaDestinatario
    ListaCfop.SetFocus
End Sub
Private Sub ListaCfopSelecionado_DblClick()
    Lista = ListaCfopSelecionado
    If Lista = "" Then Exit Sub
    ListaCfop.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaCfopSelecionado.ListCount - 1
        If ListaCfopSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaCfopSelecionado.List(A)
        End If
    Next A
    ListaCfopSelecionado.Clear
    For A = 1 To AA
        ListaCfopSelecionado.AddItem (Cpo(A))
    Next A
    CarregaTipoMovimento
    CarregaDecreto
    CarregaDestinatario
    ListaCfopSelecionado.SetFocus
End Sub
Private Sub ListaTipoMovimento_DblClick()
    Lista = ListaTipoMovimento
    If Lista = "" Then Exit Sub
    ListaTipoMovimentoSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaTipoMovimento.ListCount - 1
        If ListaTipoMovimento.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaTipoMovimento.List(A)
        End If
    Next A
    ListaTipoMovimento.Clear
    For A = 1 To AA
        ListaTipoMovimento.AddItem (Cpo(A))
    Next A
    CarregaDecreto
    ListaTipoMovimento.SetFocus
End Sub
Private Sub ListaTipoMovimentoSelecionado_DblClick()
    Lista = ListaTipoMovimentoSelecionado
    If Lista = "" Then Exit Sub
    ListaTipoMovimento.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaTipoMovimentoSelecionado.ListCount - 1
        If ListaTipoMovimentoSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaTipoMovimentoSelecionado.List(A)
        End If
    Next A
    ListaTipoMovimentoSelecionado.Clear
    For A = 1 To AA
        ListaTipoMovimentoSelecionado.AddItem (Cpo(A))
    Next A
    CarregaDecreto
    ListaTipoMovimentoSelecionado.SetFocus
End Sub
Private Sub ListaDecreto_DblClick()
    Lista = ListaDecreto
    If Lista = "" Then Exit Sub
    ListaDecretoSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaDecreto.ListCount - 1
        If ListaDecreto.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaDecreto.List(A)
        End If
    Next A
    ListaDecreto.Clear
    For A = 1 To AA
        ListaDecreto.AddItem (Cpo(A))
    Next A
    CarregaDestinatario
    ListaDecreto.SetFocus
End Sub
Private Sub ListaDecretoSelecionado_DblClick()
    Lista = ListaDecretoSelecionado
    If Lista = "" Then Exit Sub
    ListaDecreto.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaDecretoSelecionado.ListCount - 1
        If ListaDecretoSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaDecretoSelecionado.List(A)
        End If
    Next A
    ListaDecretoSelecionado.Clear
    For A = 1 To AA
        ListaDecretoSelecionado.AddItem (Cpo(A))
    Next A
    CarregaDestinatario
    ListaDecretoSelecionado.SetFocus
End Sub
Private Sub ListaDestinatario_DblClick()
    Lista = ListaDestinatario
    If Lista = "" Then Exit Sub
    ListaDestinatarioSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaDestinatario.ListCount - 1
        If ListaDestinatario.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaDestinatario.List(A)
        End If
    Next A
    ListaDestinatario.Clear
    For A = 1 To AA
        ListaDestinatario.AddItem (Cpo(A))
    Next A
    ListaDestinatario.SetFocus
End Sub
Private Sub ListaDestinatarioSelecionado_DblClick()
    Lista = ListaDestinatarioSelecionado
    If Lista = "" Then Exit Sub
    ListaDestinatario.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaDestinatarioSelecionado.ListCount - 1
        If ListaDestinatarioSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaDestinatarioSelecionado.List(A)
        End If
    Next A
    ListaDestinatarioSelecionado.Clear
    For A = 1 To AA
        ListaDestinatarioSelecionado.AddItem (Cpo(A))
    Next A
    ListaDestinatarioSelecionado.SetFocus
End Sub
Private Sub CmdTodosCfop_Click()
    For A = 0 To ListaCfop.ListCount - 1
        ListaCfopSelecionado.AddItem (ListaCfop.List(A))
    Next A
    ListaCfop.Clear
    CarregaTipoMovimento
    CarregaDecreto
    ListaCfopSelecionado.SetFocus
End Sub
Private Sub CmdNenhumCfop_Click()
    For A = 0 To ListaCfopSelecionado.ListCount - 1
        ListaCfop.AddItem (ListaCfopSelecionado.List(A))
    Next A
    ListaCfopSelecionado.Clear
    CarregaTipoMovimento
    CarregaDecreto
    ListaCfop.SetFocus
End Sub
Private Sub CmdTodosTipoMovimento_Click()
    For A = 0 To ListaTipoMovimento.ListCount - 1
        ListaTipoMovimentoSelecionado.AddItem (ListaTipoMovimento.List(A))
    Next A
    ListaTipoMovimento.Clear
    CarregaDecreto
    ListaTipoMovimentoSelecionado.SetFocus
End Sub
Private Sub CmdNenhumTipoMovimento_Click()
    For A = 0 To ListaTipoMovimentoSelecionado.ListCount - 1
        ListaTipoMovimento.AddItem (ListaTipoMovimentoSelecionado.List(A))
    Next A
    ListaTipoMovimentoSelecionado.Clear
    CarregaDecreto
    ListaTipoMovimento.SetFocus
End Sub
Private Sub CmdTodosDecreto_Click()
    For A = 0 To ListaDecreto.ListCount - 1
        ListaDecretoSelecionado.AddItem (ListaDecreto.List(A))
    Next A
    ListaDecreto.Clear
    CarregaDestinatario
    ListaDecretoSelecionado.SetFocus
End Sub
Private Sub CmdNenhumDecreto_Click()
    For A = 0 To ListaDecretoSelecionado.ListCount - 1
        ListaDecreto.AddItem (ListaDecretoSelecionado.List(A))
    Next A
    ListaDecretoSelecionado.Clear
    CarregaDestinatario
    ListaDecreto.SetFocus
End Sub
Private Sub CmdTodosDestinatario_Click()
    For A = 0 To ListaDestinatario.ListCount - 1
        ListaDestinatarioSelecionado.AddItem (ListaDestinatario.List(A))
    Next A
    ListaDestinatario.Clear
    ListaDestinatarioSelecionado.SetFocus
End Sub
Private Sub CmdNenhumDestinatario_Click()
    For A = 0 To ListaDestinatarioSelecionado.ListCount - 1
        ListaDestinatario.AddItem (ListaDestinatarioSelecionado.List(A))
    Next A
    ListaDestinatarioSelecionado.Clear
    ListaDestinatario.SetFocus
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
Private Sub TxtUltPagina_LostFocus()
    '*******************************************************
    SQL = "UPDATE  " + "T" + UsuarioCodigo + "_LivPagina  SET Pagina = " + MSqlStr(CStr(TxtUltPagina - 1))
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
End Sub
