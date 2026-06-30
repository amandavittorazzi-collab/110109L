VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Begin VB.Form FrmContExclusao 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Exclusão de Lançamentos por Lotes"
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
   Icon            =   "FrmContExclusao.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraPrincipal 
      Height          =   6345
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   11415
      _Version        =   65536
      _ExtentX        =   20135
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
      Begin VB.Frame FraSuperus 
         Caption         =   $"FrmContExclusao.frx":030A
         Height          =   2335
         Left            =   10590
         TabIndex        =   32
         Top             =   3720
         Visible         =   0   'False
         Width           =   11175
         Begin VB.CheckBox ChkTodos08 
            Caption         =   "Check1"
            Height          =   210
            Left            =   150
            TabIndex        =   35
            ToolTipText     =   "Marcar e Desmarcar Todos"
            Top             =   15
            Width           =   225
         End
         Begin VB.ListBox ListaSuperus 
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1980
            Left            =   120
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   33
            Top             =   280
            Width           =   10935
         End
         Begin Threed.SSCheck ChkGrupo 
            Height          =   225
            Left            =   405
            TabIndex        =   34
            ToolTipText     =   "Marcar e Desmarcar Grupos"
            Top             =   0
            Width           =   225
            _Version        =   65536
            _ExtentX        =   397
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "SSCheck1"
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
      End
      Begin VB.CommandButton CmdExcluir 
         Caption         =   "&Excluir"
         Height          =   900
         Left            =   720
         Picture         =   "FrmContExclusao.frx":03F3
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   5200
         Width           =   4000
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Sair"
         Height          =   900
         Left            =   6700
         Picture         =   "FrmContExclusao.frx":0CBD
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   5200
         Width           =   4000
      End
      Begin VB.Frame Frame1 
         ForeColor       =   &H000000C0&
         Height          =   705
         Left            =   700
         TabIndex        =   17
         Top             =   4440
         Width           =   10000
         Begin VB.TextBox TxtLote 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   7260
            MaxLength       =   6
            TabIndex        =   23
            Top             =   220
            Width           =   1710
         End
         Begin VB.TextBox TxtDataIni 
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
            Left            =   1350
            MaxLength       =   10
            TabIndex        =   19
            Top             =   250
            Width           =   1150
         End
         Begin VB.TextBox TxtDataFin 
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
            Left            =   2730
            MaxLength       =   10
            TabIndex        =   21
            Top             =   250
            Width           =   1150
         End
         Begin VB.Label LblLote 
            AutoSize        =   -1  'True
            Caption         =   "&Lote :"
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
            Left            =   6700
            TabIndex        =   22
            Top             =   255
            Width           =   465
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Data :"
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
            Left            =   850
            TabIndex        =   18
            Top             =   255
            Width           =   435
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "à"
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
            Left            =   2550
            TabIndex        =   20
            Top             =   255
            Width           =   90
         End
      End
      Begin Threed.SSFrame FraCod 
         Height          =   3705
         Left            =   120
         TabIndex        =   1
         Top             =   270
         Width           =   11205
         _Version        =   65536
         _ExtentX        =   19764
         _ExtentY        =   6535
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
         Begin VB.CommandButton CmdNenhum 
            Caption         =   "Desmarcar todos da Lista"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   7410
            Style           =   1  'Graphical
            TabIndex        =   31
            ToolTipText     =   "Selecionar todos da Lista"
            Top             =   2700
            Width           =   3700
         End
         Begin VB.CommandButton CmdTodos 
            Caption         =   "Selecionar todos da Lista"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   7400
            Style           =   1  'Graphical
            TabIndex        =   30
            ToolTipText     =   "Selecionar todos da Lista"
            Top             =   2340
            Width           =   3700
         End
         Begin VB.CheckBox ChkTodasEmpresas 
            Caption         =   "Check1"
            Height          =   210
            Left            =   5190
            TabIndex        =   3
            ToolTipText     =   "Marcar e Desmarcar Todos"
            Top             =   210
            Width           =   160
         End
         Begin VB.ListBox ListaEmpresa 
            Height          =   2940
            Left            =   5160
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   5
            Top             =   450
            Width           =   2050
         End
         Begin VB.CommandButton CmdAz 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   7680
            TabIndex        =   29
            Top             =   1980
            Width           =   3435
         End
         Begin VB.CheckBox ChkTodos 
            Caption         =   "DESMARCAR TODOS OS LANÇAMENTOS DO GRUPO INDEPENDENTE DA LISTA"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   435
            Left            =   7500
            TabIndex        =   28
            Top             =   3090
            Width           =   3525
         End
         Begin VB.ListBox Lista 
            Height          =   1740
            Left            =   7400
            MultiSelect     =   2  'Extended
            TabIndex        =   24
            Top             =   210
            Width           =   3700
         End
         Begin Threed.SSOption OptTipo 
            Height          =   285
            Index           =   3
            Left            =   200
            TabIndex        =   9
            Top             =   900
            Width           =   3400
            _Version        =   65536
            _ExtentX        =   5997
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "03 - Folha de Pagamento"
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
            Left            =   200
            TabIndex        =   8
            Top             =   600
            Width           =   3400
            _Version        =   65536
            _ExtentX        =   5997
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "02 - Financeiro "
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
            Index           =   6
            Left            =   200
            TabIndex        =   12
            Top             =   1800
            Width           =   3400
            _Version        =   65536
            _ExtentX        =   5997
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "06 - Vendas e Faturamento   (PEDIDOS)     "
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
            Left            =   200
            TabIndex        =   7
            Top             =   300
            Width           =   3405
            _Version        =   65536
            _ExtentX        =   5997
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "01 - Compras e Entradas Diversas  (GEMS)"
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
            Index           =   5
            Left            =   200
            TabIndex        =   11
            Top             =   1500
            Width           =   3400
            _Version        =   65536
            _ExtentX        =   5997
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "05 - Ativo Fixo e Patrimônio "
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
            Index           =   4
            Left            =   200
            TabIndex        =   10
            Top             =   1200
            Width           =   3400
            _Version        =   65536
            _ExtentX        =   5997
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "04 - Movimentação de Almoxarifado"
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
            Index           =   9
            Left            =   200
            TabIndex        =   15
            Top             =   2850
            Width           =   3400
            _Version        =   65536
            _ExtentX        =   5997
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "99 - Apuração de Resultado"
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
            Index           =   0
            Left            =   195
            TabIndex        =   16
            Top             =   3240
            Width           =   1845
            _Version        =   65536
            _ExtentX        =   3254
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "00 - Demais Lotes"
            ForeColor       =   192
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
            Index           =   7
            Left            =   200
            TabIndex        =   13
            Top             =   2130
            Width           =   3400
            _Version        =   65536
            _ExtentX        =   5997
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "07 - Vendas e Faturamento   (ECFs)     "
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
            Height          =   195
            Index           =   8
            Left            =   180
            TabIndex        =   14
            Top             =   2490
            Width           =   3795
            _Version        =   65536
            _ExtentX        =   6703
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "08 - Integração Completa Superus "
            ForeColor       =   128
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.47
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   285
            Index           =   100
            Left            =   3240
            TabIndex        =   2
            Top             =   3210
            Width           =   1845
            _Version        =   65536
            _ExtentX        =   3254
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "XX - Nenhum"
            ForeColor       =   192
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
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   300
            Left            =   7410
            Picture         =   "FrmContExclusao.frx":1587
            Top             =   1980
            Width           =   300
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Selecione as Empresa Vinculadas"
            ForeColor       =   &H00800080&
            Height          =   210
            Left            =   4920
            TabIndex        =   6
            Top             =   3420
            Width           =   2475
         End
         Begin VB.Label Label8 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   5130
            TabIndex        =   4
            Top             =   210
            Width           =   2055
         End
      End
      Begin VB.Label LblMsn 
         Alignment       =   2  'Center
         BackColor       =   &H80000002&
         Caption         =   "OS LANÇAMENTOS CONSTANTE NESTA LISTA SÃO APENAS OS NÃO BLOQUEADOS E EFETIVADOS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   240
         Left            =   700
         TabIndex        =   27
         Top             =   4140
         Width           =   10000
      End
   End
End
Attribute VB_Name = "FrmContExclusao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Lote                                                                        As String
Dim Dats                                                                        As String
Dim TabelaDestinatario                                                          As String
Dim vEmpCont                                                                    As String
Dim vEmpVinc                                                                    As String
'*********************************************************************************************************************************
Dim ClickLista                                                                  As Boolean
'*********************************************************************************************************************************
Dim Ordem                                                                       As Integer
'*********************************************************************************************************************************
Dim ClickTotasOk                                                                As Boolean
'*********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    AjusteAutomatico = False
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '*****************************************************************************************************************************
    DataIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFin = MascRet
    '*****************************************************************************************************************************
    TxtDataIni = DataIni
    TxtDataFin = DataFin
    '*****************************************************************************************************************************
    TxtLote = ""
    '*****************************************************************************************************************************
    OptTipo(100).Value = True
    OptTipo(100).Top = 10000
    '*****************************************************************************************************************************
    Me.Show
    '*****************************************************************************************************************************
    FraSuperus.Top = 3990
    FraSuperus.Left = 120
    '*****************************************************************************************************************************
    ListaEmpresa.Clear
    '*****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo <> '00' " + Chr(13)
    SQL = SQL + " AND   Codigo IN (SELECT Origem FROM ContLancamento WHERE Data BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + ")" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
            TblCons.MoveNext
        Wend
    Else
        Me.Visible = False
        MsgBox "Não há Lançamentos para o Período !!!", vbInformation, "Mensagem..."
        Set TblCons = Nothing
        Me.Visible = True
        Unload Me
        Exit Sub
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    For A = 0 To ListaEmpresa.ListCount - 1
        If Left(ListaEmpresa.List(A), 2) = TblWorkEmp("Empresa") Then
            ListaEmpresa.Selected(A) = True
            Exit For
        End If
    Next A
    '*****************************************************************************************************************************
    ListaEmpresa.TopIndex = 0
    ListaEmpresa.ListIndex = -1
    '*****************************************************************************************************************************
    If TabelaExiste("VI_SL_SUPERUS") Then
        ChkTodos.Visible = False
        '*************************************************************************************************************************
        SQL = "SELECT * From ContFechaSuperus" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " MesAno = " + MSqlStr(Format(TxtDataIni, "MMYYYY")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            MsgBox "Período Contábil Encerrado {Bloqueado}!!!!", vbInformation, "Mensagem..."
            OptTipo(0).Enabled = False
            OptTipo(1).Enabled = False
            OptTipo(2).Enabled = False
            OptTipo(3).Enabled = False
            OptTipo(4).Enabled = False
            OptTipo(5).Enabled = False
            OptTipo(6).Enabled = False
            OptTipo(7).Enabled = False
            OptTipo(9).Enabled = False
            OptTipo(7).Enabled = False
            OptTipo(9).Enabled = False
            CmdExcluir.Enabled = False
            Set TblCons = Nothing
            Exit Sub
        End If
        '*************************************************************************************************************************
    End If
    SQL = " UPDATE ContLancamento SET" + Chr(13)
    SQL = SQL + " Vinculado = SUBSTR(LOTE,1,1)" + Chr(13)
    SQL = SQL + " WHERE NVL(Vinculado,'X') <>  SUBSTR(LOTE,1,1)"
    AbreTabela.SqlSELECT (SQL)
    Integracao
    On Error Resume Next
    TxtLote.SetFocus
End Sub
Private Sub Integracao()
    SQL = " SELECT IntegracaoSuperus,IntegracaoSuperusContabil FROM CadEmpresaIntegracao" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    IntegracaoSuperusContabil = MNull(TblCons("IntegracaoSuperusContabil")) = "X"
    Set TblCons = Nothing
    If IntegracaoSuperusContabil = True Then
        For A = 1 To 7
            OptTipo(A).Enabled = False
        Next A
        OptTipo(A).Enabled = True
    Else
        For A = 1 To 7
            OptTipo(A).Enabled = True
        Next A
        OptTipo(A).Enabled = False
    End If
    OptTipo(3).Enabled = True
    OptTipo(5).Enabled = True
End Sub
Private Sub CmdTodos_Click()
    For A = 0 To Lista.ListCount - 1
        Lista.Selected(A) = True
    Next A
End Sub
Private Sub CmdNenhum_Click()
    For A = 0 To Lista.ListCount - 1
        Lista.Selected(A) = False
    Next A
End Sub
Private Sub CmdAz_Click()
    If Lista.ListCount = 0 Then Exit Sub
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    Ordem = Ordem + 1
    If Ordem = 5 Then Ordem = 1
    If Ordem = 1 Then CmdAz.Caption = "Classificar por Lote-Data-Sigla-Origem"
    If Ordem = 2 Then CmdAz.Caption = "Classificar por Data-Sigla-Origem-Lote"
    If Ordem = 3 Then CmdAz.Caption = "Classificar por Sigla-Origem-Lote-Data"
    If Ordem = 4 Then CmdAz.Caption = "Classificar por Origem-Lote-Data-Sigla"
    '*****************************************************************************************************************************
    Dim Lst(9999)                                                                   As String
    Regs = Lista.ListCount - 1
    For A = 0 To Regs
        Lst(A) = Lista.List(A)
    Next A
    For A = 0 To Regs - 1
        For B = A + 1 To Lista.ListCount - 1
            If Ordem = 1 Then
                ChaA = Mid(Lst(A), 3, 2) + Mid(Lst(A), 7, 6) + Mid(Lst(A), 21, 4) + Mid(Lst(A), 18, 2) + Mid(Lst(A), 15, 2) + Mid(Lst(A), 38, 3)
                ChaB = Mid(Lst(B), 3, 2) + Mid(Lst(B), 7, 6) + Mid(Lst(B), 21, 4) + Mid(Lst(B), 18, 2) + Mid(Lst(B), 15, 2) + Mid(Lst(B), 38, 3)
            End If
            If Ordem = 2 Then
                ChaA = Mid(Lst(A), 7, 6) + Mid(Lst(A), 21, 4) + Mid(Lst(A), 18, 2) + Mid(Lst(A), 15, 2) + Mid(Lst(A), 38, 3) + Mid(Lst(A), 3, 2)
                ChaB = Mid(Lst(B), 7, 6) + Mid(Lst(B), 21, 4) + Mid(Lst(B), 18, 2) + Mid(Lst(B), 15, 2) + Mid(Lst(B), 38, 3) + Mid(Lst(B), 3, 2)
            End If
            If Ordem = 3 Then
                ChaA = Mid(Lst(A), 21, 4) + Mid(Lst(A), 18, 2) + Mid(Lst(A), 15, 2) + Mid(Lst(A), 38, 3) + Mid(Lst(A), 3, 2) + Mid(Lst(A), 7, 6)
                ChaB = Mid(Lst(B), 21, 4) + Mid(Lst(B), 18, 2) + Mid(Lst(A), 15, 2) + Mid(Lst(B), 38, 3) + Mid(Lst(B), 3, 2) + Mid(Lst(B), 7, 6)
            End If
            If Ordem = 4 Then
                ChaA = Mid(Lst(A), 38, 3) + Mid(Lst(A), 3, 2) + Mid(Lst(A), 7, 6) + Mid(Lst(A), 21, 4) + Mid(Lst(A), 18, 2) + Mid(Lst(A), 15, 2)
                ChaB = Mid(Lst(B), 38, 3) + Mid(Lst(B), 3, 2) + Mid(Lst(B), 7, 6) + Mid(Lst(B), 21, 4) + Mid(Lst(B), 18, 2) + Mid(Lst(B), 15, 2)
            End If
            If ChaA > ChaB Then
                SWAP Lst(A), Lst(B)
            End If
        Next B
    Next A
    Lista.Clear
    For A = 0 To Regs
        Lista.AddItem (Lst(A))
    Next A
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub TxtData_DblClick()
    If Trim(TxtData) = "" Then TxtData = "X": LblData.Caption = CStr(Format(TblWorkEmp("Data"), "DD/MM/YYYY")): Exit Sub
    If Trim(TxtData) = "X" Then TxtData = "": LblData.Caption = "DO MOVIMENTO": Exit Sub
End Sub
Private Sub TxtData_GotFocus()
    TxtData.SelStart = 0
    TxtData.SelLength = Len(TxtData)
    TxtData.BackColor = &H80000016
End Sub
Private Sub TxtData_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0:  Exit Sub
    If KeyAscii <> Asc("0") Then TxtData_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("                                                                                                                               '") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
End Sub
Private Sub OptTipo_Validate(Index As Integer, Cancel As Boolean)
    If Index = 0 Then
        TxtLote.Enabled = True
    Else
        TxtLote.Enabled = False
    End If
End Sub
Private Sub OptTipo_Click(Index As Integer, Value As Integer)
    If Index = 100 Then Exit Sub
    If Index = 8 Then
        FraSuperus.Visible = True
        CarregaSuperus
    Else
        FraSuperus.Visible = False
    End If
    MascTip = "######": MascCpo = CStr(Index) + "00000": Mascara
    TxtLote = MascRet
    If Index = 9 Then TxtLote = "999999"
    If Index = 3 Or Index = 5 Or Index = 9 Then
        ChkTodos.Visible = False
    Else
        ChkTodos.Visible = True
    End If
    If TabelaExiste("VI_SL_SUPERUS") Then
        ChkTodos.Visible = False
    End If
    If Index = 0 Then
        CarregaLista
        TxtLote.Enabled = True
        TxtLote.SetFocus
        Exit Sub
    Else
        TxtLote.Enabled = False
    End If
    '*****************************************************************************************************************************
    ListaEmpresa.Clear
    '*****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo <> '00' " + Chr(13)
    SQL = SQL + " AND   Codigo IN (SELECT Origem FROM ContLancamento WHERE Data BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + ")" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
            TblCons.MoveNext
        Wend
    Else
        Me.Visible = False
        MsgBox "Não há Lançamentos para o Período !!!", vbInformation, "Mensagem..."
        Set TblCons = Nothing
        Me.Visible = True
        Unload Me
        Exit Sub
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    CarregaLista
    '*****************************************************************************************************************************
End Sub
Private Sub Lista_Click()
    If OptTipo(8).Value = True Then
        If PLstCount(Lista) = 0 Then
            FraSuperus.Visible = True
        Else
            FraSuperus.Visible = False
        End If
    End If
End Sub
Private Sub ListaEmpresa_Click()
    If ClickTotasOk = True Then Exit Sub
    If OptTipo(8).Value = True Then
        CarregaSuperus
    End If
    CarregaLista
End Sub
Private Sub CarregaSuperus()
    ListaSuperus.Clear
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " DISTINCT " + Chr(13)
    SQL = SQL + " SUBSTR(Historico,2,3) AS Tipo" + Chr(13)
    SQL = SQL + " FROM  ContLancamento " + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
    '*****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not TblCons.EOF
            If TblCons("Tipo") = "CTE" Then ListaSuperus.AddItem ("[FRETE]             CTE-Conhecimento de Transporte Eletronico")
            If TblCons("Tipo") = "DDV" Then ListaSuperus.AddItem ("[ENTRADA DE NOTAS]  DDV-Geração de devolução referente a divergência de valores")
            If TblCons("Tipo") = "ENT" Then ListaSuperus.AddItem ("[ENTRADA DE NOTAS]  ENT-Atualização de nota de entrada")
            If TblCons("Tipo") = "ERT" Then ListaSuperus.AddItem ("[ENTRADA DE NOTAS]  ERT-Registro Principal de uma Entrada com Retenção de Impostos")
            If TblCons("Tipo") = "FRT" Then ListaSuperus.AddItem ("[ENTRADA DE NOTAS]  FRT-Registro de Contas a Pagar Referente a Frete")
            If TblCons("Tipo") = "GST" Then ListaSuperus.AddItem ("[ENTRADA DE NOTAS]  GST-Registro de Contas a Pagar Referente a Guia de ST")
            If TblCons("Tipo") = "RET" Then ListaSuperus.AddItem ("[ENTRADA DE NOTAS]  RET-Registros Gerados pela Retenção de Impostos")
            If TblCons("Tipo") = "PST" Then ListaSuperus.AddItem ("[ENTRADA DE NOTAS]  PST-Geração de Contas a Pagar Referente à Guia de ST")
            If TblCons("Tipo") = "NFR" Then ListaSuperus.AddItem ("[ENTRADA DE NOTAS]  NFR-Negociação de Fornecedores")
            If TblCons("Tipo") = "FTP" Then ListaSuperus.AddItem ("[FATURAMENTO]       FTP-Faturamento Produtor Rural")
            If TblCons("Tipo") = "FTF" Then ListaSuperus.AddItem ("[FATURAMENTO]       FTF-Faturamento Devolução para fornecedor")
            If TblCons("Tipo") = "FTT" Then ListaSuperus.AddItem ("[FATURAMENTO]       FTT-Faturamento Transferência")
            If TblCons("Tipo") = "FTS" Then ListaSuperus.AddItem ("[FATURAMENTO]       FTS-Faturamento Remessa simbólica")
            If TblCons("Tipo") = "FTR" Then ListaSuperus.AddItem ("[FATURAMENTO]       FTR-Faturamento Serviço")
            If TblCons("Tipo") = "FAT" Then ListaSuperus.AddItem ("[FATURAMENTO]       FAT-Faturamento Venda")
            If TblCons("Tipo") = "FTC" Then ListaSuperus.AddItem ("[FATURAMENTO]       FTC-Faturamento Devolução de cliente")
            If TblCons("Tipo") = "FTE" Then ListaSuperus.AddItem ("[FATURAMENTO]       FTE-Faturamento Retorno evento")
            If TblCons("Tipo") = "ECF" Then ListaSuperus.AddItem ("[FATURAMENTO]       ECF-Envio de Mapa Resumo para o contábil")
            If TblCons("Tipo") = "FCO" Then ListaSuperus.AddItem ("[FATURAMENTO]       FCO-Faturamento Comissões")
            If TblCons("Tipo") = "FAD" Then ListaSuperus.AddItem ("[FATURAMENTO]       FAD-Faturamento Adiantamento de Fornecedor")
            If TblCons("Tipo") = "FCX" Then ListaSuperus.AddItem ("[FATURAMENTO]       FCX-Faturamento contra Caixa")
            If TblCons("Tipo") = "BCX" Then ListaSuperus.AddItem ("[FINANCEIRO]        BCX-Batimento de Caixa")
            If TblCons("Tipo") = "RCD" Then ListaSuperus.AddItem ("[FINANCEIRO]        RCD-Reapresentação de Cheques Devolvidos")
            If TblCons("Tipo") = "TCD" Then ListaSuperus.AddItem ("[FINANCEIRO]        TCD-Troca alinea Cheque devolvido")
            If TblCons("Tipo") = "PAG" Then ListaSuperus.AddItem ("[FINANCEIRO]        PAG-Baixa de Contas a Pagar")
            If TblCons("Tipo") = "REC" Then ListaSuperus.AddItem ("[FINANCEIRO]        REC-Baixa de Contas a Receber")
            If TblCons("Tipo") = "TCK" Then ListaSuperus.AddItem ("[FINANCEIRO]        TCK-Baixa de Ticket")
            If TblCons("Tipo") = "LTK" Then ListaSuperus.AddItem ("[FINANCEIRO]        LTK-Baixa de Lote de tickets")
            If TblCons("Tipo") = "CHD" Then ListaSuperus.AddItem ("[FINANCEIRO]        CHD-Transferência para Cheques Devolvidos")
            If TblCons("Tipo") = "CHR" Then ListaSuperus.AddItem ("[FINANCEIRO]        CHR-Baixa de Cheques a Receber")
            If TblCons("Tipo") = "ECD" Then ListaSuperus.AddItem ("[FINANCEIRO]        ECD-Cancelamento de reapresentação (Estorno)")
            If TblCons("Tipo") = "LRC" Then ListaSuperus.AddItem ("[FINANCEIRO]        LRC-Baixa de Lote de contas a receber")
            If TblCons("Tipo") = "LPG" Then ListaSuperus.AddItem ("[FINANCEIRO]        LPG-Baixa de Lote de contas a pagar")
            If TblCons("Tipo") = "LCH" Then ListaSuperus.AddItem ("[FINANCEIRO]        LCH-Baixa de Lote de Cheques a receber")
            If TblCons("Tipo") = "COP" Then ListaSuperus.AddItem ("[FINANCEIRO]        COP-Baixa de contas cooperados")
            If TblCons("Tipo") = "DEV" Then ListaSuperus.AddItem ("[FINANCEIRO]        DEV-Registro de Devoluções Referente à Divergência de Valores")
            If TblCons("Tipo") = "BCD" Then ListaSuperus.AddItem ("[FINANCEIRO]        BCD-Baixa de Cheques Devolvidos")
            If TblCons("Tipo") = "LCD" Then ListaSuperus.AddItem ("[FINANCEIRO]        LCD-Baixa de Lote de Cheques para desconto")
            If TblCons("Tipo") = "RDV" Then ListaSuperus.AddItem ("[FINANCEIRO]        RDV-Recebimento de Cheques Devolvidos")
            If TblCons("Tipo") = "CAX" Then ListaSuperus.AddItem ("[FINANCEIRO]        CAX-Transferencia entre Caixa")
            If TblCons("Tipo") = "COR" Then ListaSuperus.AddItem ("[FINANCEIRO]        COR-Transferencia de banco para caixa")
            If TblCons("Tipo") = "TES" Then ListaSuperus.AddItem ("[FINANCEIRO]        TES-Envio de Tesouraria para o Caixa (Quebras ou Sobras)")
            If TblCons("Tipo") = "LDV" Then ListaSuperus.AddItem ("[FINANCEIRO]        LDV-Lote de devolução")
            If TblCons("Tipo") = "COC" Then ListaSuperus.AddItem ("[FINANCEIRO]        COC-Conta Transitório de Conciliação")
            If TblCons("Tipo") = "GER" Then ListaSuperus.AddItem ("[FINANCEIRO]        GER-Inclusão de devolução a partir do gerencial (Ativação de Contratos)")
            If TblCons("Tipo") = "CRE" Then ListaSuperus.AddItem ("[FINANCEIRO]        CRE-Inclusão de contas a receber a partir do gerencial contratos")
            If TblCons("Tipo") = "PGD" Then ListaSuperus.AddItem ("[FINANCEIRO]        PGD-Pagamentos Diversos")
            If TblCons("Tipo") = "CHE" Then ListaSuperus.AddItem ("[FINANCEIRO]        CHE-Inclusão manual de cheques Emitidos")
            If TblCons("Tipo") = "TRF" Then ListaSuperus.AddItem ("[FINANCEIRO]        TRF-Transferência de valores do Caixa para Caixa e Caixa para Banco")
            If TblCons("Tipo") = "LCX" Then ListaSuperus.AddItem ("[FINANCEIRO]        LCX-Débitos e Créditos no Caixa")
            If TblCons("Tipo") = "ALT" Then ListaSuperus.AddItem ("[FINANCEIRO]        ALT-Alteração Loja Caixa Transitorio P/ Tickets")
            If TblCons("Tipo") = "DAT" Then ListaSuperus.AddItem ("[FINANCEIRO]        DAT-Alteração Ticket Apos Batimento Quebra ou Sobra")
            If TblCons("Tipo") = "DAL" Then ListaSuperus.AddItem ("[FINANCEIRO]        DAL-Alteração Loja Tickets P/ Caixa Transitorio")
            If TblCons("Tipo") = "DIF" Then ListaSuperus.AddItem ("[FINANCEIRO]        DIF-Diferença de Batimento C/Corrente")
            If TblCons("Tipo") = "TRA" Then ListaSuperus.AddItem ("[FINANCEIRO]        TRA-Troca de Administradora")
            If TblCons("Tipo") = "IMR" Then ListaSuperus.AddItem ("[FINANCEIRO]        IMR-Inclusão Manual Receber")
            If TblCons("Tipo") = "IMT" Then ListaSuperus.AddItem ("[FINANCEIRO]        IMT-Inclusão Manual Tickets")
            If TblCons("Tipo") = "IMD" Then ListaSuperus.AddItem ("[FINANCEIRO]        IMD-Inclusão Manual Devoluções")
            If TblCons("Tipo") = "IMP" Then ListaSuperus.AddItem ("[FINANCEIRO]        IMP-Inclusão Manual Pagar")
            If TblCons("Tipo") = "ADT" Then ListaSuperus.AddItem ("[FINANCEIRO]        ADT-Inclusão Manual Adiantamentor")
            If TblCons("Tipo") = "PAD" Then ListaSuperus.AddItem ("[FINANCEIRO]        PAD-Pagamento com Adiantamento")
            If TblCons("Tipo") = "TBC" Then ListaSuperus.AddItem ("[FINANCEIRO]        TBC-Tarifa Bancaria Ted")
            If TblCons("Tipo") = "FCS" Then ListaSuperus.AddItem ("[FINANCEIRO]        FCS-Fech.CartãO Superus")
            If TblCons("Tipo") = "BCS" Then ListaSuperus.AddItem ("[FINANCEIRO]        BCS-Fech.CartãO Superus-Abatimento")
            If TblCons("Tipo") = "RCS" Then ListaSuperus.AddItem ("[FINANCEIRO]        RCS-Recarga CartãO Pré Pago")
            If TblCons("Tipo") = "CMV" Then ListaSuperus.AddItem ("[ESTOQUE FISCAL]    CMV-Custos de Mercadorias Vendidas")
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
End Sub
Private Sub CarregaLista()
    Lista.Clear
    '*****************************************************************************************************************************
    If OptTipo(8).Value = True And PLstCount(ListaSuperus) = 0 Then
        Exit Sub
    End If
    Me.Show
    DoEvents
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    If OptTipo(8).Value = False Then
        SQL = "SELECT Empresa, Lote , Data ,  Count(*) AS Qtd, Origem As Origem FROM ContLancamento " + Chr(13)
    Else
        SQL = "SELECT Empresa, Lote , Data ,  Count(*) AS Qtd, Origem As Origem, SUBSTR(Historico,2,3) AS Tipo FROM ContLancamento " + Chr(13)
    End If
    SQL = SQL + "  WHERE " + Chr(13)
   'SQL = SQL + "  Efetivado IS NULL " + Chr(13)
   'SQL = SQL + " AND " + Chr(13)
    MascTip = "##/##/####": MascCpo = TxtDataIni: Mascara
    SQL = SQL + " Data BETWEEN  " + MascRetSql
    MascTip = "##/##/####": MascCpo = TxtDataFin: Mascara
    SQL = SQL + " AND " + MascRetSql + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    If TxtLote <> "000000" Then
        SQL = SQL + " Lote BETWEEN  " + MSqlStr(TxtLote) + " AND  " + AspTip + Left(TxtLote, 1) + "99999" + AspTip + Chr(13)
    Else
        SQL = SQL + " LPAD(Lote,1) NOT IN ("
        SQL = SQL + AspTip + "1" + AspTip + ","
        SQL = SQL + AspTip + "2" + AspTip + ","
        SQL = SQL + AspTip + "3" + AspTip + ","
        SQL = SQL + AspTip + "4" + AspTip + ","
        SQL = SQL + AspTip + "5" + AspTip + ","
        SQL = SQL + AspTip + "6" + AspTip + ","
        SQL = SQL + AspTip + "7" + AspTip + ","
        SQL = SQL + AspTip + "8" + AspTip + ","
        SQL = SQL + AspTip + "9" + AspTip + ")"
    End If
    If TxtLote <> "999999" Then
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
    End If
    '*****************************************************************************************************************************
    If OptTipo(8).Value = True Then
        SQL = SQL + PLstSel("A", ListaSuperus, 3, "M21", True, "SUBSTR(Historico,2,3)") + Chr(13)
    End If
    '*****************************************************************************************************************************
    SQL = SQL + " GROUP BY Empresa, Lote, Data, Origem "
    If OptTipo(8).Value = True Then
        SQL = SQL + ",SUBSTR(Historico,2,3)"
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            MascTip = "999999#": MascCpo = TblCons("Qtd"): Mascara
            If OptTipo(8).Value = False Then
                Lista.AddItem ("  " + TblCons("Origem") + "  " + TblCons("Lote") + "  " + CStr(Format(TblCons("Data"), "DD/MM/YYYY")) + "   " + MascRet + Space(50) + TblCons("Empresa"))
            Else
                Lista.AddItem ("  " + TblCons("Origem") + "  " + TblCons("Lote") + "  " + CStr(Format(TblCons("Data"), "DD/MM/YYYY")) + "   " + MascRet + "   " + TblCons("Tipo") + Space(44) + TblCons("Empresa"))
            End If
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    If Lista.ListCount = 0 Then
        CmdExcluir.Enabled = False
    Else
        CmdExcluir.Enabled = True
    End If
    Ordem = 0
    CmdAz_Click
    Screen.MousePointer = 0
End Sub

Private Sub TxtDataIni_GotFocus()
    TxtDataIni.SelStart = 0
    TxtDataIni.SelLength = Len(TxtDataIni)
End Sub
Private Sub TxtDataIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataIni_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataIni_LostFocus()
    If TxtDataIni <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataIni: Mascara: TxtDataIni = MascRet
    End If
End Sub
Private Sub TxtDataFin_GotFocus()
    TxtDataFin.SelStart = 0
    TxtDataFin.SelLength = Len(TxtDataFin)
End Sub
Private Sub TxtDataFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataFin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataFin_LostFocus()
    If TxtDataFin <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataFin: Mascara: TxtDataFin = MascRet
        If Right(TxtDataIni, 7) <> Right(TxtDataFin, 7) Then
            TxtDataIni.SetFocus
        End If
    End If
End Sub
Private Sub TxtLote_GotFocus()
    TxtLote.SelStart = 0
    TxtLote.SelLength = Len(TxtLote)
    TxtLote.BackColor = &H80000016
End Sub
Private Sub TxtLote_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLote_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLote_LostFocus()
    TxtLote.BackColor = &H80000005
    If Len(TxtLote) <> 0 Then
        MascTip = "######": MascCpo = TxtLote: Mascara: TxtLote = MascRet
        CarregaLista
    End If
End Sub
Private Sub ChkTodos_Click()
    ExcluidoOk = False
    CmdExcluir.Enabled = False
    Lista.Clear
    If ChkTodos.Value = 1 Then
        Lista.AddItem ("ATENÇÃO !!!")
        Lista.AddItem ("SERÃO EXCLUIDOS E DESMARCADOS")
        Lista.AddItem ("TODOS OS LANÇAMENTOS DO GRUPO...")
        CmdExcluir.Enabled = True
    Else
        CarregaLista
    End If
End Sub
Private Sub ChkTodasEmpresas_Click()
    If ClickTotasOk = True Then Exit Sub
    ClickTotasOk = True
    If ChkTodasEmpresas.Value = 0 Then
        For ALoops = 0 To ListaEmpresa.ListCount - 1
            ListaEmpresa.Selected(ALoops) = False
        Next ALoops
    Else
        For ALoops = 0 To ListaEmpresa.ListCount - 1
            ListaEmpresa.Selected(ALoops) = True
        Next ALoops
    End If
    ListaEmpresa.TopIndex = 0
    ListaEmpresa.ListIndex = -1
    ClickTotasOk = False
    If OptTipo(8).Value = True Then
        CarregaSuperus
    End If
    CarregaLista
End Sub
Private Sub CmdExcluir_Click()
    AjusteAutomatico = True
    Tit = LblMsn.Caption
    If PLstCount(ListaEmpresa) = 0 Then
        Me.Hide
        MsgBox "Selecione pelo menos uma Empresa ...", vbExclamation, "Atenção  !!!"
        Me.Show: DoEvents
        GoTo ExitSub
    End If
    If OptTipo(0) = True Then Tipo = 0
    If OptTipo(1) = True Then Tipo = 1
    If OptTipo(2) = True Then Tipo = 2
    If OptTipo(3) = True Then Tipo = 3
    If OptTipo(4) = True Then Tipo = 4
    If OptTipo(5) = True Then Tipo = 5
    If OptTipo(6) = True Then Tipo = 6
    If OptTipo(7) = True Then Tipo = 7
    If OptTipo(9) = True Then Tipo = 9
    '*****************************************************************************************************************************
    Vinculo_ContLancamento (TblWorkEmp("Data"))
    '*****************************************************************************************************************************
    If ChkTodos.Value = 1 Then
        If OptTipo(1).Value = True Then Ms = "Compras e Entradas Diversas  (GEMS) ???"
        If OptTipo(2).Value = True Then Ms = "Financeiro ???"
        If OptTipo(3).Value = True Then Ms = "Folha de Pagamento ???"
        If OptTipo(4).Value = True Then Ms = "Movimentação de Almoxarifado ???"
        If OptTipo(5).Value = True Then Ms = "Ativo Fixo e Patrimônio ???"
        If OptTipo(6).Value = True Then Ms = "Vendas e Faturamento   (PEDIDOS) ???"
        If OptTipo(7).Value = True Then Ms = "Vendas e Faturamento   (ECFs) ???"
        If OptTipo(8).Value = True Then Ms = "Integração Superus ???"
        Me.Hide
        Msg = MsgBox(UCase("DESEJA REALMENTE" + Chr(13) + Chr(13) + "EXCLUIR E DESMARCAR" + Chr(13) + Chr(13) + "TODOS OS REGISTROS" + Chr(13) + Chr(13) + Ms), vbExclamation + vbYesNo, "Atenção!")
        Me.Show: DoEvents
        If Msg = vbNo Then
            GoTo ExitSub
        End If
        FraPrincipal.Enabled = False
        '*************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '*************************************************************************************************************************
        If OptTipo(1).Value = True Then
            LblMsn.Caption = "DESMARCANDO REGISTROS CONTÁBEIS DA GEMS...": DoEvents
            SQL = "UPDATE EstGems SET" + Chr(13)
            SQL = SQL + " RegContabil = NULL" + Chr(13)
            SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
            SQL = SQL + " AND   TipoGems IN ('1','2')" + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA GEMS NA CONTLANCAMENTOCCUSTO ...": DoEvents
            SQL = " DELETE ContLancamentoCCusto" + Chr(13)
            SQL = SQL + " WHERE  Registro         IN(" + Chr(13)
            SQL = SQL + "                             SELECT Registro FROM ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("1") + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA GEMS NA CONTLANCAMENTOVINCULO ...": DoEvents
            SQL = " DELETE ContLancamentovinculo" + Chr(13)
            SQL = SQL + " WHERE  Registro          IN(" + Chr(13)
            SQL = SQL + "                             SELECT Registro FROM ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("1") + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA GEMS NA CONTLANCAMENTO ...": DoEvents
            SQL = " DELETE ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + " AND   Vinculado = " + MSqlStr("1") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
        End If
        '*************************************************************************************************************************
        If OptTipo(2).Value = True Then
            LblMsn.Caption = "DESMARCANDO REGISTROS CONTÁBEIS DO FINANCEIRO...": DoEvents
            SQL = "UPDATE FinMovimento SET" + Chr(13)
            SQL = SQL + " RegContabil = NULL" + Chr(13)
            SQL = SQL + " WHERE (" + Chr(13)
            SQL = SQL + "        Conciliado IS NULL AND Data BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
            SQL = SQL + "        OR" + Chr(13)
            SQL = SQL + "        Conciliado BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
            SQL = SQL + "       )" + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO FINANCEIRO NA CONTLANCAMENTOCCUSTO ...": DoEvents
            SQL = " DELETE ContLancamentoCCusto" + Chr(13)
            SQL = SQL + " WHERE  Registro          IN(" + Chr(13)
            SQL = SQL + "                             SELECT Registro         FROM ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("2") + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO FINANCEIRO NA CONTLANCAMENTOVINCULO ...": DoEvents
            SQL = " DELETE ContLancamentovinculo" + Chr(13)
            SQL = SQL + " WHERE  Registro          IN(" + Chr(13)
            SQL = SQL + "                             SELECT Registro         FROM ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("2") + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO FINANCEIRO NA CONTLANCAMENTO ...": DoEvents
            SQL = " DELETE ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + " AND   Vinculado = " + MSqlStr("2") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            If TabelaExiste("CONTCONTABILIZACAO") Then
                LblMsn.Caption = "EXCLUINDO REGISTROS DE CONTABILIZACAO FINANCEIRO ...": DoEvents
                SQL = " DELETE ContContabilizacao" + Chr(13)
                SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
                SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
        End If
        '*************************************************************************************************************************
        If OptTipo(3).Value = True Then
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA FOLHA NA CONTLANCAMENTOCCUSTO ...": DoEvents
            SQL = " DELETE ContLancamentoCCusto" + Chr(13)
            SQL = SQL + " WHERE  Registro          IN(" + Chr(13)
            SQL = SQL + "                             SELECT Registro         FROM ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("3") + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA FOLHA NA CONTLANCAMENTOVINCULO ...": DoEvents
            SQL = " DELETE ContLancamentovinculo" + Chr(13)
            SQL = SQL + " WHERE  Registro          IN(" + Chr(13)
            SQL = SQL + "                             SELECT Registro         FROM ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("3") + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA FOLHA NA CONTLANCAMENTO ...": DoEvents
            SQL = " DELETE ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + " AND   Vinculado = " + MSqlStr("3") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS DE CONTABILIZACAO FOLHA ...": DoEvents
            SQL = " DELETE ContContabilizacao" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
            SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
        '*************************************************************************************************************************
        If OptTipo(4).Value = True Then
            LblMsn.Caption = "DESMARCANDO REGISTROS CONTÁBEIS DA GEMS...": DoEvents
            SQL = "UPDATE EstGems SET" + Chr(13)
            SQL = SQL + " RegContabil = NULL" + Chr(13)
            SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
            SQL = SQL + " AND   TipoGems IN ('3') "
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            '********************************************************************************************************************************"
            If OptTipo(3).Value = True Then
                '*****************************************************************************************************************
                LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA FOLHA NA CONTLANCAMENTOCCUSTO ...": DoEvents
                SQL = " DELETE ContLancamentoCCusto" + Chr(13)
                SQL = SQL + " WHERE  Registro          IN(" + Chr(13)
                SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
                SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
                SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
                SQL = SQL + "                             AND   Vinculado = " + MSqlStr("3") + Chr(13)
                SQL = SQL + "                            )" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA FOLHA NA CONTLANCAMENTOVINCULO ...": DoEvents
                SQL = " DELETE ContLancamentovinculo" + Chr(13)
                SQL = SQL + " WHERE  Registro         IN(" + Chr(13)
                SQL = SQL + "                             SELECT Registro         FROM ContLancamento" + Chr(13)
                SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
                SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
                SQL = SQL + "                             AND   Vinculado = " + MSqlStr("3") + Chr(13)
                SQL = SQL + "                            )" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA FOLHA NA CONTLANCAMENTO ...": DoEvents
                SQL = " DELETE ContLancamento" + Chr(13)
                SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
                SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
                SQL = SQL + " AND   Vinculado = " + MSqlStr("3") + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                LblMsn.Caption = "EXCLUINDO REGISTROS DE CONTABILIZACAO FOLHA ...": DoEvents
                SQL = " DELETE ContContabilizacao" + Chr(13)
                SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
                SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA GEMS NA CONTLANCAMENTOCCUSTO ...": DoEvents
            SQL = " DELETE ContLancamentoCCusto" + Chr(13)
            SQL = SQL + " WHERE  Registro          IN(" + Chr(13)
            SQL = SQL + "                             SELECT Registro         FROM ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("4") + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA GEMS NA CONTLANCAMENTOVINCULO ...": DoEvents
            SQL = " DELETE ContLancamentovinculo" + Chr(13)
            SQL = SQL + " WHERE  Registro          IN(" + Chr(13)
            SQL = SQL + "                             SELECT Registro         FROM ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("4") + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA GEMS NA CONTLANCAMENTO ...": DoEvents
            SQL = " DELETE ContLancamento" + Chr(13)
            SQL = SQL + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + " AND   Vinculado = " + MSqlStr("4") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            If TabelaExiste("CONTCONTABILIZACAO") Then
                LblMsn.Caption = "EXCLUINDO REGISTROS DE CONTABILIZACAO ESTOQUE ...": DoEvents
                SQL = " DELETE ContContabilizacao" + Chr(13)
                SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
                SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
        End If
        '*************************************************************************************************************************
        If OptTipo(5).Value = True Then
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO PATRIMÔNIO NA CONTLANCAMENTOCCUSTO ...": DoEvents
            SQL = " DELETE ContLancamentoCCusto" + Chr(13)
            SQL = SQL + " WHERE  Registro          IN(" + Chr(13)
            SQL = SQL + "                             SELECT Registro         FROM ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("5") + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO PATRIMÔNIO NA CONTLANCAMENTOVINCULO ...": DoEvents
            SQL = " DELETE ContLancamentovinculo" + Chr(13)
            SQL = SQL + " WHERE  Registro          IN(" + Chr(13)
            SQL = SQL + "                             SELECT Registro         FROM ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("5") + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO PATRIMÔNIO NA CONTLANCAMENTO ...": DoEvents
            SQL = " DELETE ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + " AND   Vinculado = " + MSqlStr("5") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
        End If
        '*************************************************************************************************************************
        If OptTipo(6).Value = True Then
            LblMsn.Caption = "DESMARCANDO REGISTROS CONTÁBEIS DO VENDAPEDIDO...": DoEvents
            SQL = "UPDATE VendaPedido SET" + Chr(13)
            SQL = SQL + " RegContabil = NULL" + Chr(13)
            SQL = SQL + " WHERE DataPedido BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO VENDAPEDIDO NA CONTLANCAMENTOCCUSTO ...": DoEvents
            SQL = " DELETE ContLancamentoCCusto" + Chr(13)
            SQL = SQL + " WHERE  Registro          IN(" + Chr(13)
            SQL = SQL + "                             SELECT Registro         FROM ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("6") + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO VENDAPEDIDO NA CONTLANCAMENTOVINCULO ...": DoEvents
            SQL = " DELETE ContLancamentovinculo" + Chr(13)
            SQL = SQL + " WHERE  Registro          IN(" + Chr(13)
            SQL = SQL + "                             SELECT Registro         FROM ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("6") + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO VENDAPEDIDO NA CONTLANCAMENTO ...": DoEvents
            SQL = " DELETE ContLancamento" + Chr(13)
            SQL = SQL + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + " AND   Vinculado = " + MSqlStr("6") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            If TabelaExiste("CONTCONTABILIZACAO") Then
                LblMsn.Caption = "EXCLUINDO REGISTROS DE CONTABILIZACAO VENDAPEDIDO ...": DoEvents
                SQL = " DELETE ContContabilizacao" + Chr(13)
                SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
                SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
        End If
        '*************************************************************************************************************************
        If OptTipo(7).Value = True Then
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO VENDAEFC NA CONTLANCAMENTOCCUSTO ...": DoEvents
            SQL = "UPDATE VendaEcf SET" + Chr(13)
            SQL = SQL + " RegContabil = NULL" + Chr(13)
            SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO VENDAEFC NA CONTLANCAMENTOCCUSTO ...": DoEvents
            SQL = " DELETE ContLancamentoCCusto" + Chr(13)
            SQL = SQL + " WHERE  Registro          IN(" + Chr(13)
            SQL = SQL + "                             SELECT Registro         FROM ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("7") + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO VENDAEFC NA CONTLANCAMENTOVINCULO ...": DoEvents
            SQL = " DELETE ContLancamentovinculo" + Chr(13)
            SQL = SQL + " WHERE  Registro          IN(" + Chr(13)
            SQL = SQL + "                             SELECT Registro         FROM ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("7") + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO VENDAEFC NA CONTLANCAMENTO ...": DoEvents
            SQL = " DELETE ContLancamento" + Chr(13)
            SQL = SQL + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + " AND   Vinculado = " + MSqlStr("7") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            If TabelaExiste("CONTCONTABILIZACAO") Then
                LblMsn.Caption = "EXCLUINDO REGISTROS DE CONTABILIZACAO VENDAECF ...": DoEvents
                SQL = " DELETE ContContabilizacao" + Chr(13)
                SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
                SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
        End If
        If OptTipo(8).Value = True Then
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA LIVCTE ...": DoEvents
            SQL = "UPDATE LivCte SET " + Chr(13)
            SQL = SQL + " RegContabil = NULL" + Chr(13)
            SQL = SQL + " WHERE Emissao BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
            SQL = SQL + " AND    RegContabil       IN(" + Chr(13)
            SQL = SQL + "                             SELECT Registro FROM ContLancamento" + Chr(13)
            SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Origem")) + Chr(13)
            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("8") + Chr(13)
            SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO TB_SL_LANCCONT_CAPA NA CONTLANCAMENTOCCUSTO ...": DoEvents
            SQL = "UPDATE " + CaminhoSistemaTerceiros + ".TB_SL_LANCCONT_CAPA SET " + Chr(13)
            SQL = SQL + " Efetivado = NULL" + Chr(13)
            SQL = SQL + " WHERE DataLancamento BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
            SQL = SQL + " AND   (Efetivado)        IN(" + Chr(13)
            SQL = SQL + "                             SELECT Registro FROM ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("8") + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO TB_SL_LANCCONT_CAPA NA CONTLANCAMENTOCCUSTO ...": DoEvents
            SQL = " DELETE ContLancamentoCCusto" + Chr(13)
            SQL = SQL + " WHERE  Registro          IN(" + Chr(13)
            SQL = SQL + "                             SELECT Registro         FROM ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("8") + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO TB_SL_LANCCONT_CAPA NA CONTLANCAMENTOVINCULO ...": DoEvents
            SQL = " DELETE ContLancamentovinculo" + Chr(13)
            SQL = SQL + " WHERE  Registro          IN(" + Chr(13)
            SQL = SQL + "                             SELECT Registro         FROM ContLancamento" + Chr(13)
            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("8") + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO TB_SL_LANCCONT_CAPA NA CONTLANCAMENTO ...": DoEvents
            SQL = " DELETE ContLancamento" + Chr(13)
            SQL = SQL + PLstSel("W", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + " AND   Vinculado = " + MSqlStr("8") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
           '            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO TB_SL_LANCCONT_CAPA NA CONTLANCAMENTOCCUSTO ...": DoEvents
           '            SQL = "UPDATE " + CaminhoSistemaTerceiros + ".TB_SL_LANCCONT_CAPA SET " + Chr(13)
           '            SQL = SQL + " Efetivado = NULL" + Chr(13)
           '            SQL = SQL + " WHERE DataLancamento BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
           '            SQL = SQL + " AND     Chave IN (SELECT ChaveCapa " + CaminhoSistemaTerceiros + ".TB_SL_LANCCONT_DETALHES" + Chr(13)
           '            SQL = SQL + "                  " + PLstSel("A", ListaEmpresa, 2, "L", True, "LPAD(EmpReg,2,'0')") + Chr(13)
           '            SQL = SQL + "                  )"
           '            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
           '            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO TB_SL_LANCCONT_CAPA NA CONTLANCAMENTOCCUSTO ...": DoEvents
           '            SQL = " DELETE ContLancamentoCCusto" + Chr(13)
           '            SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
           '            SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
           '            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
           '            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
           '            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("8") + Chr(13)
           '            SQL = SQL + "                            )" + Chr(13)
           '            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
           '            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO VENDAEFC NA CONTLANCAMENTOVINCULO ...": DoEvents
           '            SQL = " DELETE ContLancamentovinculo" + Chr(13)
           '            SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
           '            SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
           '            SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
           '            SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
           '            SQL = SQL + "                             AND   Vinculado = " + MSqlStr("8") + Chr(13)
           '            SQL = SQL + "                            )" + Chr(13)
           '            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
           '            LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO VENDAEFC NA CONTLANCAMENTO ...": DoEvents
           '            SQL = " DELETE ContLancamento" + Chr(13)
           '            SQL = SQL + PLstSel("W", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
           '            SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
           '            SQL = SQL + " AND   Vinculado = " + MSqlStr("8") + Chr(13)
           '            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
        End If
        '*************************************************************************************************************************
        Screen.MousePointer = 0
        '*************************************************************************************************************************
        Lista.Clear
        ChkTodos.Value = False
        GoTo ExitSub
    End If
    Screen.MousePointer = vbHourglass
    ExcluidoOk = False
    For A = 0 To Lista.ListCount - 1
        If Lista.Selected(A) = True Then ExcluidoOk = True
    Next A
    If ExcluidoOk = False Then
        Screen.MousePointer = 0
        Me.Hide
        Msg = MsgBox("Selecione pelo menos um Lote", vbExclamation, "Atenção!")
        Me.Show: DoEvents
        GoTo ExitSub
    End If
    '*****************************************************************************************************************************
    For A = 0 To Lista.ListCount - 1
        If Lista.Selected(A) = True Then
            Emp = Trim(Right(Lista.List(A), 3))
            Lote = Mid(Lista.List(A), 7, 6)
            Dats = Mid(Lista.List(A), 15, 10)
            Tipo = Mid(Lista.List(A), 38, 3)
            MascTip = "##/##/####": MascCpo = Dats: Mascara
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO  : " + Lista.List(A)
            '*********************************************************************************************************************
            If OptTipo(1).Value = True And ChkTodos.Visible = True Then
                SQL = " UPDATE EstGems SET" + Chr(13)
                SQL = SQL + " RegContabil = NULL" + Chr(13)
                SQL = SQL + " WHERE" + Chr(13)
                SQL = SQL + " Registro IN (" + Chr(13)
                SQL = SQL + "              SELECT V.RefReg FROM ContLancamento C,ContLancamentoVinculo V" + Chr(13)
                SQL = SQL + "              WHERE C.Registro = V.Registro" + Chr(13)
                SQL = SQL + "              AND   C.Lote = " + MSqlStr(Lote) + Chr(13)
                SQL = SQL + "              AND   C.Data = " + MascRetSql + Chr(13)
                SQL = SQL + "              AND   C.Vinculado = " + MSqlStr("1") + Chr(13)
                SQL = SQL + "             )"
                AbreTabela.SqlSELECT (SQL)
            End If
            '*********************************************************************************************************************
            If OptTipo(2).Value = True And ChkTodos.Visible = True Then
                SQL = "UPDATE FinMovimento SET" + Chr(13)
                SQL = SQL + " RegContabil = NULL" + Chr(13)
                SQL = SQL + " WHERE" + Chr(13)
                SQL = SQL + " Registro IN (" + Chr(13)
                SQL = SQL + "              SELECT V.RefReg FROM ContLancamento C,ContLancamentoVinculo V" + Chr(13)
                SQL = SQL + "              WHERE C.Registro = V.Registro" + Chr(13)
                SQL = SQL + "              AND   C.Lote = " + MSqlStr(Lote) + Chr(13)
                SQL = SQL + "              AND   C.Data = " + MascRetSql + Chr(13)
                SQL = SQL + "              AND   C.Vinculado = " + MSqlStr("2") + Chr(13)
                SQL = SQL + "             )"
                AbreTabela.SqlSELECT (SQL)
            End If
            '*********************************************************************************************************************
            If OptTipo(3).Value = True And ChkTodos.Visible = True Then
                SQL = "UPDATE FOLHA       SET" + Chr(13)
                SQL = SQL + " RegContabil = NULL" + Chr(13)
                SQL = SQL + " WHERE" + Chr(13)
                SQL = SQL + " RegContabil IN (" + Chr(13)
                SQL = SQL + "                SELECT RegContabil FROM ContLancamento" + Chr(13)
                SQL = SQL + "                WHERE " + Chr(13)
                SQL = SQL + "                Lote = " + MSqlStr(Lote) + Chr(13)
                SQL = SQL + "                AND " + Chr(13)
                SQL = SQL + "                Data = " + MascRetSql + ")"
               'AbreTabela.SqlSELECT (SQL)
            End If
            '*********************************************************************************************************************
            If OptTipo(4).Value = True And ChkTodos.Visible = True Then
                SQL = " UPDATE EstGems SET" + Chr(13)
                SQL = SQL + " RegContabil = NULL" + Chr(13)
                SQL = SQL + " WHERE" + Chr(13)
                SQL = SQL + " Registro IN (" + Chr(13)
                SQL = SQL + "              SELECT V.RefReg FROM ContLancamento C,ContLancamentoVinculo V" + Chr(13)
                SQL = SQL + "              WHERE C.Registro = V.Registro" + Chr(13)
                SQL = SQL + "              AND   C.Lote = " + MSqlStr(Lote) + Chr(13)
                SQL = SQL + "              AND   C.Data = " + MascRetSql + Chr(13)
                SQL = SQL + "              AND   C.Vinculado = " + MSqlStr("4") + Chr(13)
                SQL = SQL + "             )"
                AbreTabela.SqlSELECT (SQL)
            End If
            '*********************************************************************************************************************
            If OptTipo(5).Value = True And ChkTodos.Visible = True Then
                SQL = "UPDATE CAF         SET" + Chr(13)
                SQL = SQL + " RegContabil = NULL" + Chr(13)
                SQL = SQL + " WHERE" + Chr(13)
                SQL = SQL + " RegContabil IN (" + Chr(13)
                SQL = SQL + "                SELECT RegContabil FROM ContLancamento" + Chr(13)
                SQL = SQL + "                WHERE " + Chr(13)
                SQL = SQL + "                Lote = " + MSqlStr(Lote) + Chr(13)
                SQL = SQL + "                AND " + Chr(13)
                SQL = SQL + "                Data = " + MascRetSql + ")"
               'AbreTabela.SqlSELECT (SQL)
            End If
            '*********************************************************************************************************************
            If OptTipo(6).Value = True And ChkTodos.Visible = True Then
                SQL = "UPDATE VendaPedido SET" + Chr(13)
                SQL = SQL + " RegContabil = NULL" + Chr(13)
                SQL = SQL + " WHERE" + Chr(13)
                SQL = SQL + " RegContabil IN (" + Chr(13)
                SQL = SQL + "                SELECT RegContabil FROM ContLancamento" + Chr(13)
                SQL = SQL + "                WHERE " + Chr(13)
                SQL = SQL + "                Lote = " + MSqlStr(Lote) + Chr(13)
                SQL = SQL + "                AND " + Chr(13)
                SQL = SQL + "                Data = " + MascRetSql + ")"
                AbreTabela.SqlSELECT (SQL)
            End If
            '*********************************************************************************************************************
            If OptTipo(7).Value = True And ChkTodos.Visible = True Then
                SQL = "UPDATE VendaEcf SET" + Chr(13)
                SQL = SQL + " RegContabil = NULL" + Chr(13)
                SQL = SQL + " WHERE" + Chr(13)
                SQL = SQL + " RegContabil IN (" + Chr(13)
                SQL = SQL + "                SELECT RegContabil FROM ContLancamento" + Chr(13)
                SQL = SQL + "                WHERE " + Chr(13)
                SQL = SQL + "                Lote = " + MSqlStr(Lote) + Chr(13)
                SQL = SQL + "                AND " + Chr(13)
                SQL = SQL + "                Data = " + MascRetSql + ")"
                AbreTabela.SqlSELECT (SQL)
            End If
            '*********************************************************************************************************************
            If OptTipo(8).Value = True Then
                SQL = "UPDATE " + CaminhoSistemaTerceiros + ".TB_SL_LANCCONT_CAPA SET " + Chr(13)
                SQL = SQL + " Efetivado = NULL" + Chr(13)
                SQL = SQL + " WHERE" + Chr(13)
                SQL = SQL + " Efetivado IN (" + Chr(13)
                SQL = SQL + "                SELECT Registro FROM ContLancamento" + Chr(13)
                SQL = SQL + "                WHERE Lote = " + MSqlStr(Lote) + Chr(13)
                SQL = SQL + "                AND   Data = " + MascRetSql + Chr(13)
                SQL = SQL + "                AND   SUBSTR(Historico,2,3) = " + MSqlStr(Tipo) + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
            '*********************************************************************************************************************
            If TabelaExiste("CONTCONTABILIZACAO") Then
                LblMsn.Caption = "EXCLUINDO REGISTROS DE CONTABILIZACAO ...": DoEvents
                SQL = " DELETE ContContabilizacao" + Chr(13)
                SQL = SQL + "                             " + PLstSel("W", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
                SQL = SQL + "                              AND   Data BETWEEN " + MSqlDat(TxtDataIni) + " And " + MSqlDat(TxtDataFin) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO : " + Lista.List(A) + " REGISTROS CONTÁBEIS DA FOLHA NA CONTLANCAMENTOCCUSTO ...": DoEvents
            SQL = " DELETE ContLancamentoCCusto  " + Chr(13)
            SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
            SQL = SQL + "                              SELECT Registro, Empresa FROM ContLancamento " + Chr(13)
            SQL = SQL + "                              WHERE Lote = " + MSqlStr(Lote) + Chr(13)
            SQL = SQL + "                              " + PLstSel("A", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                              AND   Data = " + MascRetSql + Chr(13)
            If OptTipo(8).Value = True Then
                SQL = SQL + "                              AND   SUBSTR(Historico,2,3) = " + MSqlStr(Tipo) + Chr(13)
            End If
            SQL = SQL + "                             )"
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO : " + Lista.List(A) + " REGISTROS CONTÁBEIS DA GEMS NA CONTLANCAMENTOVINCULO ...": DoEvents
            SQL = " DELETE ContLancamentoVinculo  " + Chr(13)
            SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
            SQL = SQL + "                              SELECT Registro, Empresa FROM ContLancamento " + Chr(13)
            SQL = SQL + "                              WHERE Lote = " + MSqlStr(Lote) + Chr(13)
            SQL = SQL + "                              " + PLstSel("A", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                              AND   Data = " + MascRetSql + Chr(13)
            If OptTipo(8).Value = True Then
                SQL = SQL + "                              AND   SUBSTR(Historico,2,3) = " + MSqlStr(Tipo) + Chr(13)
            End If
            SQL = SQL + "                             )"
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            LblMsn.Caption = "EXCLUINDO : " + Lista.List(A) + " REGISTROS CONTÁBEIS DO VENDAEFC NA CONTLANCAMENTO ...": DoEvents
            SQL = " DELETE ContLancamento " + Chr(13)
            SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
            SQL = SQL + "                              SELECT Registro, Empresa FROM ContLancamento " + Chr(13)
            SQL = SQL + "                              WHERE Lote = " + MSqlStr(Lote) + Chr(13)
            SQL = SQL + "                              " + PLstSel("A", ListaEmpresa, 2, "L", True, "Origem") + Chr(13)
            SQL = SQL + "                              AND   Data = " + MascRetSql + Chr(13)
            If OptTipo(8).Value = True Then
                SQL = SQL + "                              AND   SUBSTR(Historico,2,3) = " + MSqlStr(Tipo) + Chr(13)
            End If
            SQL = SQL + "                             )"
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
        End If
    Next A
    Me.Caption = Titulo
    Screen.MousePointer = 0
    If OptTipo(0).Value = True Then
        Lista.Clear
        Lista.ListIndex = 0
        Lista.SetFocus
        TxtLote = "000000"
    Else
        CarregaLista
        Lista.ListIndex = 0
    End If
    On Error Resume Next
    For A = 0 To 9
        OptTipo(A).Value = False
    Next A
    OptTipo(Tipo).SetFocus
    DoEvents
    GoTo ExitSub
ExitSub:
    FraPrincipal.Enabled = True
    LblMsn.Caption = Tit
    '*****************************************************************************************************************************
    ListaEmpresa.Clear
    '*****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo <> '00' " + Chr(13)
    SQL = SQL + " AND   Codigo IN (SELECT Origem FROM ContLancamento WHERE Data BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + ")" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
            TblCons.MoveNext
        Wend
    Else
        Me.Visible = False
        MsgBox "Não há Lançamentos para o Período !!!", vbInformation, "Mensagem..."
        Set TblCons = Nothing
        Me.Visible = True
        Unload Me
        Exit Sub
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    '*****************************************************************************************************************************
    If PLstCount(ListaEmpresa) > 0 Then
        SQL = "SELECT COUNT(*) AS Ok" + Chr(13)
        SQL = SQL + " FROM  ContLancamentoALterado" + Chr(13)
        SQL = SQL + PLstSel("W", ListaEmpresa, 2, "L", True, "Empresa")
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*************************************************************************************************************************
        If TblCons("OK") <> 0 Then
            MDIForm1.CmdContAjuste.Picture = MDIForm1.ImgNao
        End If
        Set TblCons = Nothing
        '*************************************************************************************************************************
    End If
    If AjusteAutomatico = True And AjusteAutomaticoContabil = True Then FrmContAjuste.Show
End Sub
Private Sub FiltraEmpresa()
    For A = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.Selected(A) = True Then
            Emp = Trim(Left(ListaEmpresa.List(A), 2))
            SQLEmpresa = " SELECT * FROM CadEmpresa" + Chr(13)
            SQLEmpresa = SQLEmpresa + " WHERE Codigo =" + MSqlStr(Emp) + Chr(13)
            SQLEmpresa = SQLEmpresa + "  AND   Codigo IN (SELECT Associacao FROM CadEmpresaGrupo WHERE Sistema = " + MSqlStr(UCase("Contabilidade")) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQLEmpresa = SQLEmpresa + "  AND CadEmpresaGrupo.Empresa<>CadEmpresa.Codigo" + ")"
            Set TblCons = AbreTabela.SqlSELECT(SQLEmpresa)
            If TblCons.EOF Then
                If vEmpCont = "" Then
                    vEmpCont = MSqlStr(Emp)
                Else
                    vEmpCont = vEmpCont + "," + MSqlStr(Emp)
                End If
            End If
            If vEmpVinc = "" Then
                vEmpVinc = MSqlStr(Emp)
            Else
                vEmpVinc = vEmpVinc + "," + MSqlStr(Emp)
            End If
            Set TblCons = Nothing
        End If
    Next A
    Exit Sub
End Sub
Private Sub ListaSuperus_Click()
    If ClickLista = True Then Exit Sub
    If ListaSuperus.ListIndex < 0 Then Exit Sub
    ListaSuperus.ToolTipText = Trim(Mid(ListaSuperus.List(ListaSuperus.ListIndex), InStr(ListaSuperus.List(ListIndex), "]") + 1))
    If ChkGrupo.Value = True Then
        Grupo = MOcor_Entre(ListaSuperus.List(ListaSuperus.ListIndex), "[", "]")
        If ListaSuperus.Selected(ListaSuperus.ListIndex) = False Then
            For A = 0 To ListaSuperus.ListCount - 1
                If InStr(ListaSuperus.List(A), Grupo) <> 0 Then
                    ClickLista = True
                    ListaSuperus.Selected(A) = False
                End If
            Next A
        Else
            For A = 0 To ListaSuperus.ListCount - 1
                If InStr(ListaSuperus.List(A), Grupo) <> 0 Then
                    ClickLista = True
                    ListaSuperus.Selected(A) = True
                End If
            Next A
        End If
    End If
    CarregaLista
    ClickLista = False
End Sub
Private Sub ChkTodos08_Click()
    ClickLista = True
    If ChkTodos08.Value = 0 Then
        For A = 0 To ListaSuperus.ListCount - 1
            ListaSuperus.Selected(A) = False
        Next A
    Else
        For A = 0 To ListaSuperus.ListCount - 1
            ListaSuperus.Selected(A) = True
        Next A
    End If
    ListaSuperus.TopIndex = 0
    ListaSuperus.ListIndex = -1
    ClickLista = False
    CarregaLista
End Sub


