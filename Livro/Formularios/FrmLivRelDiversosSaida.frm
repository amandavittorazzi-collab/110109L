VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivRelDiversosSaida 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatórios Diversos de Livros Fiscais de Saidas"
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
   Icon            =   "FrmLivRelDiversosSaida.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   50
      TabIndex        =   0
      Top             =   0
      Width           =   11445
      _Version        =   65536
      _ExtentX        =   20188
      _ExtentY        =   11201
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.76
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
      Begin VB.CheckBox ChkEcf 
         Caption         =   "Vendas Exclusivamente com ECFs"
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
         Height          =   255
         Left            =   2730
         TabIndex        =   48
         Top             =   3750
         Width           =   3555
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
         Left            =   4575
         MaxLength       =   10
         TabIndex        =   44
         Top             =   4095
         Width           =   1200
      End
      Begin VB.OptionButton OptEcf 
         Caption         =   "Notas Fiscais"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   250
         Index           =   0
         Left            =   2220
         TabIndex        =   14
         Top             =   4400
         Width           =   1400
      End
      Begin VB.OptionButton OptEcf 
         Caption         =   "Ecfs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   250
         Index           =   1
         Left            =   4020
         TabIndex        =   15
         Top             =   4400
         Width           =   765
      End
      Begin VB.OptionButton OptEcf 
         Caption         =   "Geral"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   250
         Index           =   2
         Left            =   5790
         TabIndex        =   16
         Top             =   4400
         Value           =   -1  'True
         Width           =   795
      End
      Begin VB.Frame Frame1 
         Height          =   6300
         Left            =   0
         TabIndex        =   1
         Top             =   20
         Width           =   2145
         Begin VB.ListBox ListaEmpresa 
            BackColor       =   &H80000018&
            Height          =   900
            Left            =   30
            Sorted          =   -1  'True
            TabIndex        =   3
            Top             =   360
            Width           =   2055
         End
         Begin VB.ListBox ListaEmpresaSelecionado 
            BackColor       =   &H80000018&
            Height          =   690
            Left            =   45
            Sorted          =   -1  'True
            TabIndex        =   7
            Top             =   1860
            Width           =   2055
         End
         Begin VB.CommandButton CmdNenhumEmpresa 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   1050
            Picture         =   "FrmLivRelDiversosSaida.frx":030A
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   1260
            Width           =   350
         End
         Begin VB.CommandButton CmdTodosEmpresa 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   705
            Picture         =   "FrmLivRelDiversosSaida.frx":04D4
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   1260
            Width           =   350
         End
         Begin VB.ListBox ListaCfop 
            BackColor       =   &H80000018&
            Height          =   1320
            Left            =   60
            Sorted          =   -1  'True
            TabIndex        =   9
            Top             =   2865
            Width           =   2050
         End
         Begin VB.ListBox ListaCfopSelecionado 
            BackColor       =   &H80000018&
            Height          =   1320
            Left            =   30
            Sorted          =   -1  'True
            TabIndex        =   13
            Top             =   4875
            Width           =   2050
         End
         Begin VB.CommandButton CmdTodosCfop 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   705
            Picture         =   "FrmLivRelDiversosSaida.frx":069E
            Style           =   1  'Graphical
            TabIndex        =   10
            Top             =   4200
            Width           =   350
         End
         Begin VB.CommandButton CmdNenhumCfop 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   1050
            Picture         =   "FrmLivRelDiversosSaida.frx":0868
            Style           =   1  'Graphical
            TabIndex        =   11
            Top             =   4200
            Width           =   350
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   30
            TabIndex        =   2
            Top             =   150
            Width           =   2055
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   30
            TabIndex        =   6
            Top             =   1620
            Width           =   2055
         End
         Begin VB.Label Label8 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "CFOP"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   60
            TabIndex        =   8
            Top             =   2610
            Width           =   2055
         End
         Begin VB.Label Label9 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   255
            Left            =   30
            TabIndex        =   12
            Top             =   4590
            Width           =   2055
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6300
         Left            =   6650
         TabIndex        =   25
         Top             =   52
         Width           =   4815
         _Version        =   65536
         _ExtentX        =   8493
         _ExtentY        =   11112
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
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   2190
            Picture         =   "FrmLivRelDiversosSaida.frx":0A32
            Style           =   1  'Graphical
            TabIndex        =   29
            Top             =   780
            Width           =   350
         End
         Begin VB.CommandButton CmdTodosTipoMovimento 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   2190
            Picture         =   "FrmLivRelDiversosSaida.frx":0BFC
            Style           =   1  'Graphical
            TabIndex        =   28
            Top             =   390
            Width           =   350
         End
         Begin VB.CommandButton CmdNenhumDecreto 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   2190
            Picture         =   "FrmLivRelDiversosSaida.frx":0DC6
            Style           =   1  'Graphical
            TabIndex        =   35
            Top             =   1740
            Width           =   350
         End
         Begin VB.CommandButton CmdTodosDecreto 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   2190
            Picture         =   "FrmLivRelDiversosSaida.frx":0F90
            Style           =   1  'Graphical
            TabIndex        =   34
            Top             =   1350
            Width           =   350
         End
         Begin VB.ListBox ListaDecreto 
            BackColor       =   &H80000018&
            Height          =   690
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   33
            Top             =   1425
            Width           =   2050
         End
         Begin VB.ListBox ListaDecretoSelecionado 
            BackColor       =   &H80000018&
            Height          =   690
            Left            =   2580
            Sorted          =   -1  'True
            TabIndex        =   37
            Top             =   1395
            Width           =   2050
         End
         Begin VB.ListBox ListaTipoMovimentoSelecionado 
            BackColor       =   &H80000018&
            Height          =   690
            Left            =   2580
            Sorted          =   -1  'True
            TabIndex        =   31
            Top             =   420
            Width           =   2050
         End
         Begin VB.ListBox ListaTipoMovimento 
            BackColor       =   &H80000018&
            Height          =   690
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   27
            Top             =   450
            Width           =   2050
         End
         Begin VB.CommandButton CmdNenhumDestinatario 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   2340
            Picture         =   "FrmLivRelDiversosSaida.frx":115A
            Style           =   1  'Graphical
            TabIndex        =   41
            Top             =   4560
            Width           =   350
         End
         Begin VB.ListBox ListaDestinatarioSelecionado 
            BackColor       =   &H80000018&
            Height          =   900
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   43
            Top             =   5160
            Width           =   4500
         End
         Begin VB.ListBox ListaDestinatario 
            BackColor       =   &H80000018&
            Height          =   2160
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   39
            Top             =   2340
            Width           =   4500
         End
         Begin VB.CommandButton CmdTodosDestinatario 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   1980
            Picture         =   "FrmLivRelDiversosSaida.frx":1324
            Style           =   1  'Graphical
            TabIndex        =   40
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
            TabIndex        =   32
            Top             =   1170
            Width           =   2055
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   2580
            TabIndex        =   36
            Top             =   1140
            Width           =   2055
         End
         Begin VB.Label Label11 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   2580
            TabIndex        =   30
            Top             =   165
            Width           =   2055
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "TIPO MOVIMENTO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   26
            Top             =   195
            Width           =   2055
         End
         Begin VB.Label Label7 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "DESTINATÁRIO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   38
            Top             =   2100
            Width           =   4500
         End
         Begin VB.Label Label5 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   42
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
         Left            =   5050
         TabIndex        =   24
         ToolTipText     =   "Sair"
         Top             =   5700
         Width           =   1395
         _Version        =   65536
         _ExtentX        =   2469
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelDiversosSaida.frx":14EE
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   450
         Left            =   3650
         TabIndex        =   23
         ToolTipText     =   "Imprimir o Relatório"
         Top             =   5700
         Width           =   1395
         _Version        =   65536
         _ExtentX        =   2469
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelDiversosSaida.frx":1808
      End
      Begin Threed.SSFrame FraData 
         Height          =   600
         Left            =   2200
         TabIndex        =   17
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
            TabIndex        =   19
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtDatMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   21
            Top             =   200
            Width           =   1400
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Período  :"
            Height          =   210
            Left            =   240
            TabIndex        =   18
            Top             =   210
            Width           =   675
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2700
            TabIndex        =   20
            Top             =   195
            Width           =   120
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   285
         Left            =   2200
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
         Picture         =   "FrmLivRelDiversosSaida.frx":1B22
         FillStyle       =   1
         CaptionStyle    =   1
      End
      Begin Threed.SSCommand CmdFiltrar 
         Height          =   450
         Left            =   2250
         TabIndex        =   22
         ToolTipText     =   "Filtrar Dados"
         Top             =   5700
         Width           =   1395
         _Version        =   65536
         _ExtentX        =   2469
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelDiversosSaida.frx":1B3E
      End
      Begin Threed.SSFrame FraRelatorio 
         Height          =   3555
         Left            =   2250
         TabIndex        =   45
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4305
         _Version        =   65536
         _ExtentX        =   7594
         _ExtentY        =   6271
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
            Height          =   3030
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   46
            Top             =   360
            Width           =   4035
         End
      End
      Begin VB.Label Label15 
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
         Left            =   2775
         TabIndex        =   47
         Top             =   4095
         Width           =   1350
      End
   End
End
Attribute VB_Name = "FrmLivRelDiversosSaida"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Codigo As String
Dim Lista As String
Dim RedutorIni As String
Dim RedutorFim As String
Dim Opcao As Integer
Dim CfopSelOk As Boolean
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Termometro.Visible = False
    Me.Show
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara
    TxtDatMin = MascRet
    '****************************************************************************************************************************
    For A = 1 To 31
        If Format(CDate(MascRet) + A, "MMYY") <> Format(CDate(MascRet), "MMYY") Then Exit For
        Final = Format(CDate(MascRet) + A, "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = Final: Mascara
    TxtDatMax = MascRet
    '****************************************************************************************************************************
    GeraNomeTabelaDestinatario
    '****************************************************************************************************************************
    Relatorios
    Me.Show
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '****************************************************************************************************************************
    ListaCfop.Clear
    ListaCfopSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        If TblCons("Codigo") = TblWorkEmp("Empresa") Then
            ListaEmpresaSelecionado.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        Else
            ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        End If
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCfop WHERE Codigo BETWEEN  " + MSqlStr("5000") + " AND " + MSqlStr("7999") + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaCfop.AddItem (TblCons("Codigo") + "-" + TblCons("Nome"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Registro FROM VendaPedido"
    SQL = SQL + " WHERE CFOP IN('5101','6101','5102','6102')"
    SQL = SQL + " AND DataPedido BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax)
    SQL = SQL + " AND ROWNUM = 1"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        ChkEcf.Value = 0
    Else
        ChkEcf.Value = 1
    End If
    Set TblCons = Nothing
    CfopSelOk = False
    '****************************************************************************************************************************
    If CaminhoCliente = "SAVEG" Then
        ChkEcf.Value = 1
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub Relatorios()
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivPagina"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_LivPagina (Empresa VARCHAR2(2) ,Pagina NUMBER(3))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 1 To 99
        SQL = "INSERT INTO  " + "T" + UsuarioCodigo + "_LivPagina VALUES(" + MSqlStr(MFormat(A, "##")) + "," + MSqlNum("0") + ")"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    TxtUltPagina = "1"
    '****************************************************************************************************************************
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    '****************************************************************************************************************************
    Open Arq For Output As #1
    '****************************************************************************************************************************
    Print #1, MLeftSt("Titulo                                  ", 40) + "NomedoRpt"
   'Print #1, MLeftSt("Cfop/Decreto                            ", 40) + "LivResCfopSaidaSVi.rpt"
   'Print #1, MLeftSt("Cfop/Tip/Transf.                        ", 40) + "LivCfopSaidas.rpt"
   'Print #1, MLeftSt("Cfop/Tipo                               ", 40) + "LivResCfopSaidasIV.rpt"
   'Print #1, MLeftSt("Consistência                            ", 40) + "LivConsSaidaI.rpt"
   'Print #1, MLeftSt("Consistência_Ecf                        ", 40) + "LivConsSaidaII.rpt"
   'Print #1, MLeftSt("G.I.A.                                  ", 40) + "LivResInfGiSaídasIII.rpt"
    Print #1, MLeftSt("Resumo_Cfop                             ", 40) + "LivResCfopSaidaSVII.rpt"
   'Print #1, MLeftSt("Resumo_Saída                            ", 40) + "LivSaidaResII.rpt"
    Print #1, MLeftSt("Resumo_Aliq/Cfop                        ", 40) + "LivResAliqSaidasV.rpt"
    Print #1, MLeftSt("Transf.Saídas                           ", 40) + "LivSaidaTrans.rpt"
    Close #1
    '****************************************************************************************************************************
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        WW = UCase(WW)
        If Len(WW) > 0 Then
            Nome = Trim(Left(WW, 40))
            Rpt = UCase(Trim(Mid(WW, 41)))
            Rpt = Replace(Rpt, UCase(".Rpt"), "")
            If InStr(Rpt, UCase("LivEntrada?")) <> 0 Or (ArquivExiste(CaminhoRelatorio + Rpt + ".Rpt")) Then
                ListaRelatorio.AddItem (Left(UCase(Nome) + Space(40), 40) + UCase(Rpt))
            End If
        End If
    Wend
    Close #1
End Sub
Private Sub ListaRelatorio_Click()
    Me.Caption = Titulo + "         " + ListaRelatorio.List(ListaRelatorio.ListIndex)
    TxtUltPagina = "1"
End Sub
Private Sub CmdImpOK_Click()
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox UCase("Selecione pelo menos uma Empresa"), vbCritical, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção !!!"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    If ListaDestinatarioSelecionado.ListCount = 0 And Trim(UCase(Left(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41), 6))) <> "LIVAPU" Then
        MsgBox UCase("Selecione pelo menos um Destinatario"), vbCritical, "Atenção   !!!"
        ListaDestinatario.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set FormName = Me
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivPagina"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivPagina"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivPagina"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA    VARCHAR2(2),"
    SQL = SQL + " ULTPAGINA  NUMBER(5))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivPagina"
    SQL = SQL + " (EMPRESA,ULTPAGINA) "
    SQL = SQL + " VALUES ("
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ","
    SQL = SQL + MSqlStr(Val(TxtUltPagina) - 1) + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA VARCHAR2(2),"
    SQL = SQL + " PERIODO VARCHAR2(128),"
    SQL = SQL + " ULTPAGINA  NUMBER(5))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 0 To FormName.ListaEmpresaSelecionado.ListCount - 1
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs"
        SQL = SQL + " (EMPRESA,PERIODO,ULTPAGINA)"
        SQL = SQL + " VALUES ("
        SQL = SQL + MSqlStr(Left(FormName.ListaEmpresaSelecionado.List(A), 2)) + ","
        SQL = SQL + MSqlStr(" PERÍODO : " + TxtDatMin + " A " + TxtDatMax) + ","
        SQL = SQL + MSqlStr(Val(TxtUltPagina) - 1) + ")"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Analisando arquivos ..."
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA VARCHAR2(2),"
    SQL = SQL + " PERIODO VARCHAR2(128),"
    SQL = SQL + " ULTPAGINA  NUMBER(5))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs"
        SQL = SQL + " (EMPRESA,PERIODO,ULTPAGINA )"
        SQL = SQL + " VALUES ("
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2)) + ","
        SQL = SQL + MSqlStr(" PERÍODO : " + TxtDatMin + " A " + TxtDatMax) + ","
        SQL = SQL + MSqlStr(Val(TxtUltPagina) - 1) + ")"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    If Trim(UCase(Left(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41), 6))) = "LIVAPU" Then
        Criar_LivSaldoApuRel
    Else
        Criar_LivSaidaRel
    End If
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio...": DoEvents
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) + ".Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivSaidaTrans.rpt") Then
        '************************************************************************************************************************
        Sql_LivSaidaTrans
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivResAliqSaidasV.rpt") Then
        '************************************************************************************************************************
        Sql_LivResAliqSaidasV
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Me.Caption = Titulo: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Sql_LivSaidaTrans()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivSaidaRel.Registro," + Chr(13)
    SQL = SQL + "     LivSaidaRel.Empresa," + Chr(13)
    SQL = SQL + "     LivSaidaRel.NumeracaoInicial," + Chr(13)
    SQL = SQL + "     LivSaidaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivSaidaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivSaidaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.IsentASIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.OutrasIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.Destinatario," + Chr(13)
    SQL = SQL + "     LivSaidaRel.Decreto," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.FantASIa," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM  " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSaidaRel LivSaidaRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CadDestinatario CadDestinatario," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivSaidaRel.Destinatario = CadDestinatario.Codigo" + Chr(13)
    SQL = SQL + " AND   CADDestinatario.CnpjCpf = CadEmpresa.Cnpj" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivSaidaRel.Empresa ASC," + Chr(13)
    SQL = SQL + "     LivSaidaRel.Destinatario ASC," + Chr(13)
    SQL = SQL + "     LivSaidaRel.Registro ASC," + Chr(13)
    SQL = SQL + "     LivSaidaRel.Decreto ASC" + Chr(13)
End Sub
Private Sub Sql_LivResAliqSaidasV()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivSaidaRel.Registro," + Chr(13)
    SQL = SQL + "     LivSaidaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivSaidaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.AliquotaIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.IsentASIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.OutrasIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.ComPlemento," + Chr(13)
    SQL = SQL + "     LivSaidaRel.ImpostoIpi," + Chr(13)
    SQL = SQL + "     LivCfop.Codigo," + Chr(13)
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
    SQL = SQL + " FROM  " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSaidaRel LivSaidaRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".LivCfop LivCfop," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivSaidaRel.Cfop = LivCfop.Codigo" + Chr(13)
    SQL = SQL + " AND   LivSaidaRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivSaidaRel.AliquotaIcms ASC," + Chr(13)
    SQL = SQL + "     LivCfop.Codigo ASC" + Chr(13)
End Sub
Private Sub OptEcf_Click(Index As Integer)
    '****************************************************************************************************************************
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    '****************************************************************************************************************************
    ListaDecreto.Clear
    ListaDecretoSelecionado.Clear
    '****************************************************************************************************************************
    ListaDestinatario.Clear
    ListaDestinatarioSelecionado.Clear
    '****************************************************************************************************************************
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
    CfopSelOk = False
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox UCase("Selecione pelo menos uma Empresa"), vbCritical, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    If ListaCfopSelecionado.ListCount = 0 Then
        MsgBox UCase("Selecione pelo menos um Cfop"), vbCritical, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    '****************************************************************************************************************************
    ListaDecreto.Clear
    ListaDecretoSelecionado.Clear
    '****************************************************************************************************************************
    ListaDestinatario.Clear
    ListaDestinatarioSelecionado.Clear
    '****************************************************************************************************************************
    If TxtDatMin = "" Or TxtDatMax = "" Then
        MsgBox "Verifique datas sem preenchimento ...", vbExclamation, "Atenção   !!!"
        TxtDatMin.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set FormName = Me
    '****************************************************************************************************************************
    SQL = "DELETE LivSaidaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '******************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '******************************************************************************************************************
    MascTip = "##/##/####": MascCpo = FormName.TxtDatMin: Mascara: DatMin = MascRetSql
    MascTip = "##/##/####": MascCpo = FormName.TxtDatMax: Mascara: DatMax = MascRetSql
    '******************************************************************************************************************
    FormName.Caption = "Selecionado VendaPedido ..."
    '******************************************************************************************************************
    If (FormName.OptEcf(0).Value = True Or FormName.OptEcf(2).Value = True) Then
        If VendasExclusivaEcf = True Then
            '**************************************************************************************************************
            'CFOP 5102 E 6102 QUE TRANSFORMARA EM 5929
            '**************************************************************************************************************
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
            '**************************************************************************************************************
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.Empresa IN ("
            For A = 0 To FormName.ListaEmpresaSelecionado.ListCount - 1
                If A <> 0 Then
                    SQL = SQL + " , "
                End If
                SQL = SQL + MSqlStr(Left(FormName.ListaEmpresaSelecionado.List(A), 2))
            Next A
            SQL = SQL + " ) " + Chr(13)
            '**************************************************************************************************************
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.Nota IS NOT NULL" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.Cfop >= " + MSqlStr("5000") + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " SUBSTR(VendaPedido.Cfop,2,3) IN ("
            SQL = SQL + MSqlStr("102") + ")"
            SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
            SQL = SQL + " AND CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons(0) <> 0 Then
                '**************************************************************************************************************
                FormName.Termometro.Visible = True
                FormName.Termometro.Min = 0
                FormName.Termometro.Value = 0
                FormName.Termometro.Max = TblCons(0) + 1
                '**************************************************************************************************************
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " VendaPedido.Registro," + Chr(13)
                SQL = SQL + " VendaPedido.CanceladoOk," + Chr(13)
                SQL = SQL + " VendaPedido.UsuarioCadastro," + Chr(13)
                SQL = SQL + " VendaPedido.RegFiscal," + Chr(13)
                SQL = SQL + " VendaPedido.DataPedido," + Chr(13)
                SQL = SQL + " VendaPedido.Nota," + Chr(13)
                SQL = SQL + " VendaPedido.Serie," + Chr(13)
                SQL = SQL + " VendaPedido.Destinatario," + Chr(13)
                SQL = SQL + " VendaPedido.ValorContabil," + Chr(13)
                SQL = SQL + " VendaPedido.Cfop," + Chr(13)
                If CaminhoCliente = "SAVEG" Then
                    SQL = SQL + " " + MSqlStr("233") + " AS TipoMovimento," + Chr(13)
                    SQL = SQL + " " + MSqlStr("0030") + " AS Decreto," + Chr(13)
                Else
                    SQL = SQL + " VendaPedido.TipoMovimento AS TipoMovimento," + Chr(13)
                    SQL = SQL + " NVL(CadTipoMovimento.Decreto,'0000') AS Decreto," + Chr(13)
                End If
                SQL = SQL + " VendaPedido.ValorContabil AS Contabil " + " ," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IcmsBase," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IcmsImposto," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS Aliquota," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IcmsIsento," + Chr(13)
                SQL = SQL + " VendaPedido.ValorContabil AS IcmsOutras," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IcmsSt," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiBase," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiImposto," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiCredito," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiIsento, " + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiOutras, " + Chr(13)
                SQL = SQL + " Cep.UF AS UF  " + Chr(13)
                SQL = SQL + " FROM " + Chr(13)
                SQL = SQL + " VendaPedido," + Chr(13)
                SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
                SQL = SQL + " Cep," + Chr(13)
                SQL = SQL + " CadTipoMovimento " + Chr(13)
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Destinatario.Cep = Cep.Codigo " + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " VendaPedido.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
                '**************************************************************************************************************
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " VendaPedido.Empresa IN ("
                For A = 0 To FormName.ListaEmpresaSelecionado.ListCount - 1
                    If A <> 0 Then
                        SQL = SQL + " , "
                    End If
                    SQL = SQL + MSqlStr(Left(FormName.ListaEmpresaSelecionado.List(A), 2))
                Next A
                SQL = SQL + " ) " + Chr(13)
                '**************************************************************************************************************
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " VendaPedido.Nota IS NOT NULL" + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " VendaPedido.Cfop >= " + MSqlStr("5000") + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " SUBSTR(VendaPedido.Cfop,2,3) IN ("
                SQL = SQL + MSqlStr("102") + ")"
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + "  SUBSTR(VendaPedido.Cfop,2,3) <> " + MSqlStr("929")
                SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
                SQL = SQL + " AND CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
                SQL = SQL + " ORDER BY VendaPedido.DataPedido, VendaPedido.Registro " + Chr(13)
                Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
                '**************************************************************************************************************
                TblConsVendaPedido.MoveFirst
                '**************************************************************************************************************
                FormName.Caption = "Incluindo no LivSaidaTmp ..."
                '**************************************************************************************************************
                While Not (TblConsVendaPedido.EOF)
                    '**************************************************************************************************************
                    FormName.Termometro.Value = FormName.Termometro.Value + 1
                    DoEvents
                    '**************************************************************************************************************
                    SQL = "INSERT INTO LivSaidaTmp (" + Chr(13)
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
                    SQL = SQL + MSqlStr(TblConsVendaPedido("RegFiscal")) + ", " + Chr(13)         'RegFiscal
                    MascTip = "##/##/####": MascCpo = TblConsVendaPedido("DataPedido"): Mascara
                    SQL = SQL + MascRetSql + ", " + Chr(13)                                                         'DataEmissao
                    If TblConsVendaPedido("Serie") <> "CT" Then
                        SQL = SQL + MSqlStr("NF") + ", " + Chr(13)                                          'Especie
                    Else
                        SQL = SQL + MSqlStr("CT") + ", " + Chr(13)                                          'Especie
                    End If
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoInicial
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoFinal
                    If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                        If TblConsVendaPedido("Serie") <> "CT" Then
                            SQL = SQL + MSqlStr(TblConsVendaPedido("Serie")) + ", " + Chr(13)               'Serie
                        Else
                            SQL = SQL + MSqlStr("UN") + ", " + Chr(13)                                      'Serie
                        End If
                    Else
                        SQL = SQL + MSqlStr("1") + ", " + Chr(13)                                          'Serie
                    End If
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'SubSerie
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Destinatario")) + ", " + Chr(13)               'Destinatario
                    SQL = SQL + MSqlStr(TblConsVendaPedido("TipoMovimento")) + ", " + Chr(13)              'TipoMovimento
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Decreto")) + ", " + Chr(13)                    'Decreto
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'NaturezaDip
                    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
                        SQL = SQL + MSqlStr(Left(TblConsVendaPedido("Cfop"), 1) + "929") + ", " + Chr(13)   'Cfop
                    Else
                        SQL = SQL + MSqlStr(TblConsVendaPedido("Cfop")) + ", " + Chr(13)                    'Cfop
                    End If
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Ciopi
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Referencia
                    SQL = SQL + MSqlStr(TblConsVendaPedido("UF")) + ", " + Chr(13)                         'UF
                    SQL = SQL + MSqlNum(TblConsVendaPedido("Contabil")) + ", " + Chr(13)             'ValorContabil
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsBase")) + ", " + Chr(13)             'BaseCalculoIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("Aliquota")) + ", " + Chr(13)             'AliquotaIcms
                    SQL = SQL + MSqlNum(Int(TblConsVendaPedido("IcmsImposto") * 100 + 0.5) / 100) + ", " + Chr(13)   'ImpostoIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsIsento")) + ", " + Chr(13)           'IsentasIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsOutras")) + ", " + Chr(13)           'OutrasIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsSt")) + ", " + Chr(13)               'IcmsST
                    COMPLEMENTO = 0
                    If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaPedido("IpiCredito"))
                    SQL = SQL + MSqlNum(COMPLEMENTO) + ", " + Chr(13)                               'Complemento
                    '**************************************************************************************************************
                    If TipoEmpresa = "I" Then
                        SQL = SQL + MSqlNum(TblConsVendaPedido("IpiBase")) + ", " + Chr(13)          'BaseCalculoIpi
                        If TblConsVendaPedido("IpiBase") <> 0 Then
                            AliquotaIpi = TblConsVendaPedido("IpiCredito") / TblConsVendaPedido("IpiBase") * 100
                        Else
                            AliquotaIpi = 0
                        End If
                        SQL = SQL + MSqlNum(AliquotaIpi) + ", " + Chr(13)                           'AliquotaIpi
                        SQL = SQL + MSqlNum(TblConsVendaPedido("IpiImposto")) + ", " + Chr(13)       'ImpostoIpi
                        SQL = SQL + MSqlNum(TblConsVendaPedido("IpiIsento")) + ", " + Chr(13)        'IsentasIpi
                        SQL = SQL + MSqlNum(TblConsVendaPedido("IpiOutras")) + ", " + Chr(13)        'OutrasIpi
                    Else
                        SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                          'BaseCalculoIpi
                        AliquotaIpi = 0
                        SQL = SQL + MSqlNum(AliquotaIpi) + ", " + Chr(13)                           'AliquotaIpi
                        SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                   'ImpostoIpi
                        SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                   'IsentasIpi
                        SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                   'OutrasIpi
                    End If
                    '**************************************************************************************************************
                    If Not (IsNull(TblConsVendaPedido("CanceladoOk"))) Then
                        SQL = SQL + MSqlStr("NOTA FISCAL CANCELADA") + ") " + Chr(13)                         'Observacao
                    Else
                        SQL = SQL + MSqlStr(" ") + ") " + Chr(13)                                             'Observacao
                    End If
                    AbreTabela.SqlSELECT (SQL)
                    TblConsVendaPedido.MoveNext
                Wend
                Set TblConsVendaPedido = Nothing
                FormName.Termometro.Value = FormName.Termometro.Max
            End If
        End If
        '**************************************************************************************************************
        'CFOP DIFERENTES DE 5102 E 6102
        '**************************************************************************************************************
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
        '**************************************************************************************************************
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " VendaPedido.Empresa IN ("
        For A = 0 To FormName.ListaEmpresaSelecionado.ListCount - 1
            If A <> 0 Then
                SQL = SQL + " , "
            End If
            SQL = SQL + MSqlStr(Left(FormName.ListaEmpresaSelecionado.List(A), 2))
        Next A
        SQL = SQL + " ) " + Chr(13)
        '**************************************************************************************************************
        If FormName.ListaCfopSelecionado.ListCount > 0 Then
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.Cfop IN ("
            For A = 0 To FormName.ListaCfopSelecionado.ListCount - 1
                If A = 0 And Mid(FormName.ListaCfopSelecionado.List(A), 2, 3) = "929" Then
                    If Mid(FormName.ListaCfopSelecionado.List(A), 2, 3) = "929" Then CfopSelOk = True
                    If A <> 0 Then
                        SQL = SQL + " , "
                    End If
                    SQL = SQL + MSqlStr(Left(FormName.ListaCfopSelecionado.List(A), 4))
                Else
                    If Mid(FormName.ListaCfopSelecionado.List(A), 2, 3) = "929" Then CfopSelOk = True
                    If A <> 0 And Mid(FormName.ListaCfopSelecionado.List(A), 2, 3) <> "929" Then
                        SQL = SQL + " , "
                    End If
                    If Mid(FormName.ListaCfopSelecionado.List(A), 2, 3) <> "929" Then
                        SQL = SQL + MSqlStr(Left(FormName.ListaCfopSelecionado.List(A), 4))
                    End If
                End If
            Next A
            SQL = SQL + " ) " + Chr(13)
        End If
        '**************************************************************************************************************
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " VendaPedido.Nota IS NOT NULL" + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.Cfop >= " + MSqlStr("5000") + Chr(13)
        If VendasExclusivaEcf = True Or OptEcf(2).Value = False Then
            SQL = SQL + " AND    SUBSTR(VendaPedido.Cfop,2,3) NOT IN ("
            If VendasExclusivaEcf = True Then
                SQL = SQL + MSqlStr("102")
            End If
            If OptEcf(2).Value = False Then
                If VendasExclusivaEcf = True Then SQL = SQL + ","
                SQL = SQL + MSqlStr("929")
            End If
            SQL = SQL + ")" + Chr(13)
        End If
        SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
        SQL = SQL + " AND CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) <> 0 Then
            '**************************************************************************************************************
            FormName.Termometro.Visible = True
            FormName.Termometro.Min = 0
            FormName.Termometro.Value = 0
            FormName.Termometro.Max = TblCons(0) + 1
            '**************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " VendaPedido.Registro," + Chr(13)
            SQL = SQL + " VendaPedido.CanceladoOk," + Chr(13)
            SQL = SQL + " VendaPedido.UsuarioCadastro," + Chr(13)
            SQL = SQL + " VendaPedido.RegFiscal," + Chr(13)
            SQL = SQL + " VendaPedido.DataPedido," + Chr(13)
            SQL = SQL + " VendaPedido.Nota," + Chr(13)
            SQL = SQL + " VendaPedido.Serie," + Chr(13)
            SQL = SQL + " VendaPedido.Destinatario," + Chr(13)
            SQL = SQL + " VendaPedido.ValorContabil," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.Cfop," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.TipoMovimento," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.Decreto," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IcmsBase + VendaPedidoFiscais.IcmsIsento + VendaPedidoFiscais.IcmsOutras  + VendaPedidoFiscais.IpiCredito + VendaPedidoFiscais.IcmsSt AS Contabil " + " ," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IcmsBase," + Chr(13)
            '------------------------------------------------------
            '          DECODE PARA COMPLEMENTO DE ICMS
            '------------------------------------------------------
            SQL = SQL + " DECODE(VendaPedido.ValorContabil, 0, VendaPedido.Icms, VendaPedidoFiscais.IcmsImposto) As IcmsImposto," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.Aliquota," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IcmsIsento," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IcmsOutras," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IcmsSt," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiBase," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiImposto," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiCredito," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiIsento, " + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiOutras, " + Chr(13)
            SQL = SQL + " Cep.UF AS UF  " + Chr(13)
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
            '**************************************************************************************************************
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.Empresa IN ("
            For A = 0 To FormName.ListaEmpresaSelecionado.ListCount - 1
                If A <> 0 Then
                    SQL = SQL + " , "
                End If
                SQL = SQL + MSqlStr(Left(FormName.ListaEmpresaSelecionado.List(A), 2))
            Next A
            SQL = SQL + " ) " + Chr(13)
            '**************************************************************************************************************
            If FormName.ListaCfopSelecionado.ListCount > 0 Then
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " VendaPedidoFiscais.Cfop IN ("
                For A = 0 To FormName.ListaCfopSelecionado.ListCount - 1
                    If A = 0 And Mid(FormName.ListaCfopSelecionado.List(A), 2, 3) = "929" Then
                        If Mid(FormName.ListaCfopSelecionado.List(A), 2, 3) = "929" Then CfopSelOk = True
                        If A <> 0 Then
                            SQL = SQL + " , "
                        End If
                        SQL = SQL + MSqlStr(Left(FormName.ListaCfopSelecionado.List(A), 4))
                    Else
                        If Mid(FormName.ListaCfopSelecionado.List(A), 2, 3) = "929" Then CfopSelOk = True
                        If A <> 0 And Mid(FormName.ListaCfopSelecionado.List(A), 2, 3) <> "929" Then
                            SQL = SQL + " , "
                        End If
                        If Mid(FormName.ListaCfopSelecionado.List(A), 2, 3) <> "929" Then
                            SQL = SQL + MSqlStr(Left(FormName.ListaCfopSelecionado.List(A), 4))
                        End If
                    End If
                Next A
                SQL = SQL + " ) " + Chr(13)
            End If
            '**************************************************************************************************************
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.Nota IS NOT NULL" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.Cfop >= " + MSqlStr("5000") + Chr(13)
            If VendasExclusivaEcf = True Or OptEcf(2).Value = False Then
                SQL = SQL + " AND    SUBSTR(VendaPedido.Cfop,2,3) NOT IN ("
                If VendasExclusivaEcf = True Then
                    SQL = SQL + MSqlStr("102")
                End If
                If OptEcf(2).Value = False Then
                    If VendasExclusivaEcf = True Then SQL = SQL + ","
                    SQL = SQL + MSqlStr("929")
                End If
                SQL = SQL + ")" + Chr(13)
            End If
            SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
            SQL = SQL + " AND CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
            SQL = SQL + " ORDER BY VendaPedido.DataPedido, VendaPedido.Registro " + Chr(13)
            Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
            '**************************************************************************************************************
            If Not (TblConsVendaPedido.EOF) Then
                TblConsVendaPedido.MoveFirst
                '**********************************************************************************************************
                While Not (TblConsVendaPedido.EOF)
                    '******************************************************************************************************
                    FormName.Termometro.Value = FormName.Termometro.Value + 1
                    DoEvents
                    '******************************************************************************************************
                    SQL = "INSERT INTO LivSaidaTmp (" + Chr(13)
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
                    SQL = SQL + " Complemento, " + Chr(13)
                    SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                    SQL = SQL + " AliquotaIpi, " + Chr(13)
                    SQL = SQL + " ImpostoIpi, " + Chr(13)
                    SQL = SQL + " IsentasIpi, " + Chr(13)
                    SQL = SQL + " OutrasIpi, " + Chr(13)
                    SQL = SQL + " Observacao) " + Chr(13)
                    SQL = SQL + " VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Registro")) + ", " + Chr(13)                                 'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                          'Empresa
                    SQL = SQL + MSqlStr(TblConsVendaPedido("UsuarioCadastro")) + ", " + Chr(13)                          'Usuario
                    SQL = SQL + MSqlStr(TblConsVendaPedido("RegFiscal")) + ", " + Chr(13)                                'RegFiscal
                    MascTip = "##/##/####": MascCpo = TblConsVendaPedido("DataPedido"): Mascara
                    SQL = SQL + MascRetSql + ", " + Chr(13)                                                              'DataEmissao
                    If TblConsVendaPedido("Serie") <> "CT" Then
                        SQL = SQL + MSqlStr("NF") + ", " + Chr(13)                                                        'Especie
                    Else
                        SQL = SQL + MSqlStr("CT") + ", " + Chr(13)                                                        'Especie
                    End If
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                                     'NumeracaoInicial
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                                     'NumeracaoFinal
                    If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                        If TblConsVendaPedido("Serie") <> "CT" Then
                            SQL = SQL + MSqlStr(TblConsVendaPedido("Serie")) + ", " + Chr(13)                             'Serie
                        Else
                            SQL = SQL + MSqlStr("UN") + ", " + Chr(13)                                                    'Serie
                        End If
                    Else
                        SQL = SQL + MSqlStr("1") + ", " + Chr(13)                                                        'Serie
                    End If
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                                           'SubSerie
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Destinatario")) + ", " + Chr(13)                             'Destinatario
                    SQL = SQL + MSqlStr(TblConsVendaPedido("TipoMovimento")) + ", " + Chr(13)                            'TipoMovimento
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Decreto")) + ", " + Chr(13)                                  'Decreto
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                                           'NaturezaDip
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Cfop")) + ", " + Chr(13)                                      'Cfop
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                                           'Ciopi
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                                           'Referencia
                    SQL = SQL + MSqlStr(TblConsVendaPedido("UF")) + ", " + Chr(13)                                       'UF
                    SQL = SQL + MSqlNum(TblConsVendaPedido("Contabil")) + ", " + Chr(13)                                 'ValorContabil
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsBase")) + ", " + Chr(13)                                 'BaseCalculoIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("Aliquota")) + ", " + Chr(13)                                 'AliquotaIcms
                    SQL = SQL + MSqlNum(Int(TblConsVendaPedido("IcmsImposto") * 100 + 0.5) / 100) + ", " + Chr(13)       'ImpostoIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsIsento")) + ", " + Chr(13)                               'IsentasIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsOutras")) + ", " + Chr(13)                               'OutrasIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsSt")) + ", " + Chr(13)                                   'IcmsST
                    COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaPedido("IpiCredito"))
                    SQL = SQL + MSqlNum(COMPLEMENTO) + ", " + Chr(13)                                                    'Complemento
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IpiBase")) + ", " + Chr(13)                                  'BaseCalculoIpi
                    If TblConsVendaPedido("IpiBase") <> 0 Then
                        AliquotaIpi = TblConsVendaPedido("IpiCredito") / TblConsVendaPedido("IpiBase") * 100
                    Else
                        AliquotaIpi = 0
                    End If
                    SQL = SQL + MSqlNum(AliquotaIpi) + ", " + Chr(13)                                                    'AliquotaIpi
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IpiImposto")) + ", " + Chr(13)                               'ImpostoIpi
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IpiIsento")) + ", " + Chr(13)                                'IsentasIpi
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IpiOutras")) + ", " + Chr(13)                                'OutrasIpi
                    If Not (IsNull(TblConsVendaPedido("CanceladoOk"))) Then
                        SQL = SQL + MSqlStr("NOTA FISCAL CANCELADA") + ") " + Chr(13)                                     'Observacao
                    Else
                        SQL = SQL + MSqlStr(" ") + ") " + Chr(13)                                                         'Observacao
                    End If
                    AbreTabela.SqlSELECT (SQL)
                    TblConsVendaPedido.MoveNext
                Wend
            End If
            Set TblConsVendaPedido = Nothing
            FormName.Termometro.Value = FormName.Termometro.Max
        End If
    End If
    If FormName.OptEcf(1).Value = True Or FormName.OptEcf(2).Value = True Then
        If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
            '********************************************************************************
            '   ECFS
            '********************************************************************************
            SQL = "SELECT  Cnpj,Cep FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            CnpjEmp = TblCons("Cnpj")
            SQL = "SELECT  UF FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
            Set TblConsCep = AbreTabela.SqlSELECT(SQL)
            UF = TblConsCep("UF")
            Set TblConsCep = Nothing
            '*********************************************************
            SQL = "SELECT Codigo FROM " + TabelaDestinatario + " WHERE CnpjCpf = " + MSqlStr(CnpjEmp)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Destinatario = TblCons("Codigo")
            Set TblCons = Nothing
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
            For A = 0 To FormName.ListaEmpresaSelecionado.ListCount - 1
                If A <> 0 Then
                    SQL = SQL + " , "
                End If
                SQL = SQL + MSqlStr(Left(FormName.ListaEmpresaSelecionado.List(A), 2))
            Next A
            SQL = SQL + " ) " + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Data BETWEEN " + DatMin + " AND " + DatMax
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Registro IN (SELECT Registro FROM VendaEcfFiscais)"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons(0) <> 0 Then
                '*******************************************************
                FormName.Termometro.Visible = True
                FormName.Termometro.Min = 0
                FormName.Termometro.Value = 0
                FormName.Termometro.Max = TblCons(0) + 1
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
                For A = 0 To FormName.ListaEmpresaSelecionado.ListCount - 1
                    If A <> 0 Then
                        SQL = SQL + " , "
                    End If
                    SQL = SQL + MSqlStr(Left(FormName.ListaEmpresaSelecionado.List(A), 2))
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
                    FormName.Termometro.Value = FormName.Termometro.Value + 1
                    DoEvents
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
                    SQL = SQL + " IpiImposto , " + Chr(13)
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
                                    SQL = "INSERT INTO LivSaidaTmp (" + Chr(13)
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
                                    If CaminhoCliente = "SAVEG" Then
                                        If TblConsVendaEcfFiscais("Aliquota") = 18 Then Ref = "A - 18"
                                        If TblConsVendaEcfFiscais("Aliquota") = 7 Then Ref = "B -  7"
                                        If TblConsVendaEcfFiscais("Aliquota") = 12 Then Ref = "C - 12"
                                        If TblConsVendaEcfFiscais("Aliquota") = 25 Then Ref = "D - 25"
                                        If TblConsVendaEcfFiscais("IcmsIsento") <> 0 Then Ref = "E - IS"
                                        If TblConsVendaEcfFiscais("IcmsSt") <> 0 Then Ref = "F - ST"
                                        If TblConsVendaEcfFiscais("Decreto") = 0 Then Ref = "G - CANC"
                                    End If
                                    SQL = SQL + MSqlStr(Ref) + ", " + Chr(13)                                             'Referencia
                                    SQL = SQL + MSqlStr(UF) + ", " + Chr(13)                                              'UF
                                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Contabil")) + ", " + Chr(13)         'ValorContabil
                                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsBase")) + ", " + Chr(13)         'BaseCalculoIcms
                                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Aliquota")) + ", " + Chr(13)         'AliquotaIcms
                                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsImposto")) + ", " + Chr(13)      'ImpostoIcms
                                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsIsento")) + ", " + Chr(13)       'IsentasIcms
                                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsOutras")) + ", " + Chr(13)       'OutrasIcms
                                    'SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsSt")) + ", " + Chr(13)           'IcmsST
                                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                          'IcmsST  ' LEONARDO 07/11/2016
                                    COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaEcfFiscais("IcmsOutras"))
                                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'Complemento
                                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'BaseCalculoIpi
                                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'AliquotaIpi
                                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'ImpostoIpi
                                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'IsentasIpi
                                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'OutrasIpi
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
                FormName.Termometro.Value = FormName.Termometro.Max
                Set TblConsVendaEcf = Nothing
            End If
        Else
            '**************************************************************************************************************
            'ECFS
            '**************************************************************************************************************
            SQL = "SELECT  Cnpj,Cep FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            CnpjEmp = TblCons("Cnpj")
            SQL = "SELECT  UF FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
            Set TblConsCep = AbreTabela.SqlSELECT(SQL)
            UF = TblConsCep("UF")
            Set TblConsCep = Nothing
            '**************************************************************************************************************
            SQL = "SELECT Codigo FROM " + TabelaDestinatario + " WHERE CnpjCpf = " + MSqlStr(CnpjEmp)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Destinatario = TblCons("Codigo")
            Set TblCons = Nothing
            '**************************************************************************************************************
            On Error Resume Next
            SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr"
            AbreTabela.SqlSELECT (SQL)
            On Error GoTo 0
            '**************************************************************************************************************
            SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr" + Chr(13)
            SQL = SQL + " AS " + Chr(13)
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + " " + MSqlStr("00000000") + " AS Registro ," + Chr(13)
            SQL = SQL + " " + MSqlStr("000000") + " AS Inicial ," + Chr(13)
            SQL = SQL + " " + MSqlStr("999999") + " AS Final ," + Chr(13)
            SQL = SQL + " VendaEcf.Ecf AS Ecf ," + Chr(13)
            SQL = SQL + " VendaEcf.Data AS Data ," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Aliquota AS Aliquota," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.TipoMovimento AS TipoMovimento ," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Cfop AS Cfop," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Decreto AS Decreto ,  " + Chr(13)
            SQL = SQL + " SUM(IcmsBase + IcmsIsento + IcmsOutras  + IpiCredito) AS Contabil " + " ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IcmsBase) AS IcmsBase ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IcmsST) AS IcmsST ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IcmsIsento) AS IcmsIsento ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IcmsOutras) AS IcmsOutras ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IpiBase) AS IpiBase ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IpiIsento) AS IpiIsento ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IpiOutras) AS IpiOutras ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IpiCredito) AS IpiCredito ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IcmsImposto) AS IcmsImposto ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IpiImposto) AS IpiImposto  " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " VendaEcf , " + Chr(13)
            SQL = SQL + " VendaEcfFiscais   " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " VendaEcf.CanceladoOk IS NULL" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaEcf.GerencialOk IS NULL" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaEcf.Registro = VendaEcfFiscais.Registro" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Registro IN ("
            SQL = SQL + "                              SELECT Registro  " + Chr(13)
            SQL = SQL + "                              FROM " + Chr(13)
            SQL = SQL + "                              VendaEcf " + Chr(13)
            SQL = SQL + "                              WHERE " + Chr(13)
            SQL = SQL + "                              Empresa IN ("
            For A = 0 To FormName.ListaEmpresaSelecionado.ListCount - 1
                If A <> 0 Then
                    SQL = SQL + " , "
                End If
                SQL = SQL + MSqlStr(Left(FormName.ListaEmpresaSelecionado.List(A), 2))
            Next A
            SQL = SQL + "                                         ) " + Chr(13)
            SQL = SQL + "                              AND " + Chr(13)
            SQL = SQL + "                              Data BETWEEN " + DatMin + " AND " + DatMax
            SQL = SQL + "                              )"
            SQL = SQL + " GROUP BY  " + Chr(13)
            SQL = SQL + " VendaEcf.Ecf ," + Chr(13)
            SQL = SQL + " VendaEcf.Data ," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Aliquota ," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.TipoMovimento ," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Cfop  ," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Decreto   " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '**************************************************************************************************************
            SQL = " SELECT ROWID ,Ecf , Data  " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr" + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '**************************************************************************************************************
            FormName.Termometro.Visible = False
            '**************************************************************************************************************
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                '**************************************************************************************************************
                While Not (TblCons.EOF)
                    FormName.Caption = "Agrupando Ecf : " + TblCons("Ecf") + "        " + CStr(TblCons("Data")) + " ..."
                    RowId = TblCons("RowId")
                    MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara: DataSql = MascRetSql
                    '**********************************************************************************************************
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr SET " + Chr(13)
                    SQL = SQL + " Registro = (" + Chr(13)
                    SQL = SQL + "            SELECT MIN(Registro) " + Chr(13)
                    SQL = SQL + "            FROM " + Chr(13)
                    SQL = SQL + "            VendaEcf" + Chr(13)
                    SQL = SQL + "            WHERE " + Chr(13)
                    SQL = SQL + "            Ecf = " + MSqlStr(TblCons("Ecf")) + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            Data = " + DataSql
                    SQL = SQL + "            )" + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    SQL = SQL + " ROWID = ROWIDTOCHAR(" + MSqlStr(RowId) + ")"
                    AbreTabela.SqlSELECT (SQL)
                    '**********************************************************************************************************
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr SET " + Chr(13)
                    SQL = SQL + " Inicial = (" + Chr(13)
                    SQL = SQL + "            SELECT MIN(Inicial)" + Chr(13)
                    SQL = SQL + "            FROM " + Chr(13)
                    SQL = SQL + "            VendaEcf" + Chr(13)
                    SQL = SQL + "            WHERE " + Chr(13)
                    SQL = SQL + "            CanceladoOk IS NULL" + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            GerencialOk IS NULL" + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            Ecf = " + MSqlStr(TblCons("Ecf")) + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            Data = " + DataSql
                    SQL = SQL + "            )" + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    SQL = SQL + " ROWID = ROWIDTOCHAR(" + MSqlStr(RowId) + ")"
                    AbreTabela.SqlSELECT (SQL)
                    '**********************************************************************************************************
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr SET " + Chr(13)
                    SQL = SQL + " Final = (" + Chr(13)
                    SQL = SQL + "            SELECT MAX(Final)" + Chr(13)
                    SQL = SQL + "            FROM " + Chr(13)
                    SQL = SQL + "            VendaEcf" + Chr(13)
                    SQL = SQL + "            WHERE " + Chr(13)
                    SQL = SQL + "            CanceladoOk IS NULL" + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            GerencialOk IS NULL" + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            Ecf = " + MSqlStr(TblCons("Ecf")) + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            Data = " + DataSql
                    SQL = SQL + "            )" + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    SQL = SQL + " ROWID = ROWIDTOCHAR(" + MSqlStr(RowId) + ")"
                    AbreTabela.SqlSELECT (SQL)
                    '**********************************************************************************************************
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '**************************************************************************************************************
            SQL = " SELECT Count(*)  " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr" + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons(0) <> 0 Then
                '**********************************************************************************************************
                FormName.Termometro.Visible = True
                FormName.Termometro.Min = 0
                FormName.Termometro.Value = 0
                FormName.Termometro.Max = TblCons(0) + 1
                '**********************************************************************************************************
                SQL = " SELECT *  " + Chr(13)
                SQL = SQL + " FROM " + Chr(13)
                SQL = SQL + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr" + Chr(13)
                SQL = SQL + " ORDER BY Ecf, Data, Aliquota , TipoMovimento" + Chr(13)
                Set TblConsVendaEcfFiscais = AbreTabela.SqlSELECT(SQL)
                '**********************************************************************************************************
                TblConsVendaEcfFiscais.MoveFirst
                '**********************************************************************************************************
                FormName.Caption = "Incluindo Ecfs no LivSaidaTmp ..."
                '**********************************************************************************************************
                While Not (TblConsVendaEcfFiscais.EOF)
                    '******************************************************************************************************
                    FormName.Termometro.Value = FormName.Termometro.Value + 1
                    DoEvents
                    '******************************************************************************************************
                    If Val(TblConsVendaEcfFiscais("Cfop")) >= 5000 Then
                        '**************************************************************************************************
                        SQL = " SELECT Cfop ,LivrosIcms , LivrosIpi FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TblConsVendaEcfFiscais("TipoMovimento"))
                        Set TblConsTipoMov = AbreTabela.SqlSELECT(SQL)
                        Ok = True
                        If IsNull(TblConsTipoMov("Cfop")) Then Ok = False
                        If Not (IsNull(TblConsTipoMov("Cfop"))) Then
                            If Left(TblConsTipoMov("Cfop"), 1) <> "S" Then Ok = False
                        End If
                        If IsNull(TblConsTipoMov("LivrosIcms")) Then Ok = False
                        '**************************************************************************************************
                        If Ok = True Then
                            '**********************************************************************************************
                            MascTip = "##/##/####": MascCpo = TblConsVendaEcfFiscais("Data"): Mascara: DataSql = MascRetSql
                            '**********************************************************************************************
                            SQL = " SELECT * " + Chr(13)
                            SQL = SQL + " FROM " + Chr(13)
                            SQL = SQL + " VendaEcf" + Chr(13)
                            SQL = SQL + " WHERE " + Chr(13)
                            SQL = SQL + " Registro = " + MSqlStr(TblConsVendaEcfFiscais("Registro")) + Chr(13)
                            Set TblConsVendaEcf = AbreTabela.SqlSELECT(SQL)
                            '**********************************************************************************************
                            SQL = "INSERT INTO LivSaidaTmp (" + Chr(13)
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
                            SQL = SQL + " Complemento, " + Chr(13)
                            SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                            SQL = SQL + " AliquotaIpi, " + Chr(13)
                            SQL = SQL + " ImpostoIpi, " + Chr(13)
                            SQL = SQL + " IsentasIpi, " + Chr(13)
                            SQL = SQL + " OutrasIpi, " + Chr(13)
                            SQL = SQL + " Observacao) " + Chr(13)
                            SQL = SQL + " VALUES ( " + Chr(13)
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Registro")) + ", " + Chr(13)                    'Registro
                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                         'Empresa
                            SQL = SQL + MSqlStr(TblConsVendaEcf("UsuarioCadastro")) + ", " + Chr(13)                    'Usuario
                            SQL = SQL + MSqlStr(TblConsVendaEcf("RegFiscal")) + ", " + Chr(13)                     'RegFiscal
                            MascTip = "##/##/####": MascCpo = TblConsVendaEcf("Data"): Mascara
                            SQL = SQL + MascRetSql + ", " + Chr(13)                                                             'DataEmissao
                            SQL = SQL + MSqlStr("MR") + ", " + Chr(13)                                                 'Especie
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Inicial")) + ", " + Chr(13)                     'NumeracaoInicial
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Final")) + ", " + Chr(13)                       'NumeracaoFinal
                            SQL = SQL + MSqlStr(TblConsVendaEcf("Ecf")) + ", " + Chr(13)                                'Serie
                            SQL = SQL + MSqlStr(TblConsVendaEcf("Ecf")) + ", " + Chr(13)                                'SubSerie
                            SQL = SQL + MSqlStr(Destinatario) + ", " + Chr(13)                                           'Destinatario
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("TipoMovimento")) + ", " + Chr(13)               'TipoMovimento
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Decreto")) + ", " + Chr(13)                     'Decreto
                            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                                 'NaturezaDip
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Cfop")) + ", " + Chr(13)                        'Cfop
                            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                                 'Ciopi
                            Ref = ""
                            If CaminhoCliente = "SAVEG" Then
                                If TblConsVendaEcfFiscais("Aliquota") = 18 Then Ref = "A - 18"
                                If TblConsVendaEcfFiscais("Aliquota") = 7 Then Ref = "B -  7"
                                If TblConsVendaEcfFiscais("Aliquota") = 12 Then Ref = "C - 12"
                                If TblConsVendaEcfFiscais("Aliquota") = 25 Then Ref = "D - 25"
                                If TblConsVendaEcfFiscais("IcmsIsento") <> 0 Then Ref = "E - IS"
                                If TblConsVendaEcfFiscais("IcmsSt") <> 0 Then Ref = "F - ST"
                                If TblConsVendaEcfFiscais("Decreto") = 0 Then Ref = "G - CANC"
                            End If
                            SQL = SQL + MSqlStr(Ref) + ", " + Chr(13)                                                    'Referencia
                            SQL = SQL + MSqlStr(UF) + ", " + Chr(13)                                                     'UF
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Contabil")) + ", " + Chr(13)                'ValorContabil
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsBase")) + ", " + Chr(13)                'BaseCalculoIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Aliquota")) + ", " + Chr(13)                'AliquotaIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsImposto")) + ", " + Chr(13)             'ImpostoIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsIsento")) + ", " + Chr(13)              'IsentasIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsOutras")) + ", " + Chr(13)              'OutrasIcms
                            'SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsSt")) + ", " + Chr(13)           'IcmsST
                            SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                          'IcmsST  ' LEONARDO 07/11/2016
                            COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaEcfFiscais("IcmsOutras"))
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                  'Complemento
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                  'BaseCalculoIpi
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                  'AliquotaIpi
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                  'ImpostoIpi
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                  'IsentasIpi
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                  'OutrasIpi
                            SQL = SQL + MSqlStr(" ") + ") "                                                              'Observacao
                            AbreTabela.SqlSELECT (SQL)
                        End If
                    End If
                    TblConsVendaEcfFiscais.MoveNext
                Wend
            End If
            Set TblConsVendaEcfFiscais = Nothing
            FormName.Termometro.Value = FormName.Termometro.Max
            Set TblConsVendaEcf = Nothing
        End If
        If CfopSelOk = True Then BlocoX929
    End If
    '******************************************************************************************************************
    FormName.Termometro.Visible = False
    Screen.MousePointer = 0
    FormName.Termometro.Visible = False
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaTipoMovimento
End Sub
Private Sub BlocoX929()
    '****************************************************************************************************************************
    Set FormName = Me
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '******************************************************************************************************************
    MascTip = "##/##/####": MascCpo = FormName.TxtDatMin: Mascara: DatMin = MascRetSql
    MascTip = "##/##/####": MascCpo = FormName.TxtDatMax: Mascara: DatMax = MascRetSql
    '******************************************************************************************************************
    FormName.Caption = "Selecionado VendaPedido X929..."
    '******************************************************************************************************************
    If (FormName.OptEcf(0).Value = True Or FormName.OptEcf(2).Value = True) Then
        If VendasExclusivaEcf = True Then
            '**************************************************************************************************************
            'CFOP 5102 E 6102 QUE TRANSFORMARA EM 5929
            '**************************************************************************************************************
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
            '**************************************************************************************************************
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.Empresa IN ("
            For A = 0 To FormName.ListaEmpresaSelecionado.ListCount - 1
                If A <> 0 Then
                    SQL = SQL + " , "
                End If
                SQL = SQL + MSqlStr(Left(FormName.ListaEmpresaSelecionado.List(A), 2))
            Next A
            SQL = SQL + " ) " + Chr(13)
            '**************************************************************************************************************
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.Nota IS NOT NULL" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.Cfop >= " + MSqlStr("5000") + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " SUBSTR(VendaPedido.Cfop,2,3) IN ("
            SQL = SQL + MSqlStr("102") + ")"
            SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
            SQL = SQL + " AND CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons(0) <> 0 Then
                '**************************************************************************************************************
                FormName.Termometro.Visible = True
                FormName.Termometro.Min = 0
                FormName.Termometro.Value = 0
                FormName.Termometro.Max = TblCons(0) + 1
                '**************************************************************************************************************
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " VendaPedido.Registro," + Chr(13)
                SQL = SQL + " VendaPedido.CanceladoOk," + Chr(13)
                SQL = SQL + " VendaPedido.UsuarioCadastro," + Chr(13)
                SQL = SQL + " VendaPedido.RegFiscal," + Chr(13)
                SQL = SQL + " VendaPedido.DataPedido," + Chr(13)
                SQL = SQL + " VendaPedido.Nota," + Chr(13)
                SQL = SQL + " VendaPedido.Serie," + Chr(13)
                SQL = SQL + " VendaPedido.Destinatario," + Chr(13)
                SQL = SQL + " VendaPedido.ValorContabil," + Chr(13)
                SQL = SQL + " VendaPedido.Cfop," + Chr(13)
                If CaminhoCliente = "SAVEG" Then
                    SQL = SQL + " " + MSqlStr("233") + " AS TipoMovimento," + Chr(13)
                    SQL = SQL + " " + MSqlStr("0030") + " AS Decreto," + Chr(13)
                Else
                    SQL = SQL + " VendaPedido.TipoMovimento AS TipoMovimento," + Chr(13)
                    SQL = SQL + " NVL(CadTipoMovimento.Decreto,'0000') AS Decreto," + Chr(13)
                End If
                SQL = SQL + " VendaPedido.ValorContabil AS Contabil " + " ," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IcmsBase," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IcmsImposto," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS Aliquota," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IcmsIsento," + Chr(13)
                SQL = SQL + " VendaPedido.ValorContabil AS IcmsOutras," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IcmsSt," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiBase," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiImposto," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiCredito," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiIsento, " + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiOutras, " + Chr(13)
                SQL = SQL + " Cep.UF AS UF  " + Chr(13)
                SQL = SQL + " FROM " + Chr(13)
                SQL = SQL + " VendaPedido," + Chr(13)
                SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
                SQL = SQL + " Cep," + Chr(13)
                SQL = SQL + " CadTipoMovimento " + Chr(13)
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Destinatario.Cep = Cep.Codigo " + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " VendaPedido.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
                '**************************************************************************************************************
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " VendaPedido.Empresa IN ("
                For A = 0 To FormName.ListaEmpresaSelecionado.ListCount - 1
                    If A <> 0 Then
                        SQL = SQL + " , "
                    End If
                    SQL = SQL + MSqlStr(Left(FormName.ListaEmpresaSelecionado.List(A), 2))
                Next A
                SQL = SQL + " ) " + Chr(13)
                '**************************************************************************************************************
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " VendaPedido.Nota IS NOT NULL" + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " VendaPedido.Cfop >= " + MSqlStr("5000") + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " SUBSTR(VendaPedido.Cfop,2,3) IN ("
                SQL = SQL + MSqlStr("102") + ")"
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + "  SUBSTR(VendaPedido.Cfop,2,3) <> " + MSqlStr("929")
                SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
                SQL = SQL + " AND CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
                SQL = SQL + " ORDER BY VendaPedido.DataPedido, VendaPedido.Registro " + Chr(13)
                Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
                '**************************************************************************************************************
                TblConsVendaPedido.MoveFirst
                '**************************************************************************************************************
                FormName.Caption = "Incluindo no LivSaidaTmp ..."
                '**************************************************************************************************************
                While Not (TblConsVendaPedido.EOF)
                    '**************************************************************************************************************
                    FormName.Termometro.Value = FormName.Termometro.Value + 1
                    DoEvents
                    '**************************************************************************************************************
                    SQL = "INSERT INTO LivSaidaTmp (" + Chr(13)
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
                    SQL = SQL + MSqlStr(TblConsVendaPedido("RegFiscal")) + ", " + Chr(13)         'RegFiscal
                    MascTip = "##/##/####": MascCpo = TblConsVendaPedido("DataPedido"): Mascara
                    SQL = SQL + MascRetSql + ", " + Chr(13)                                                         'DataEmissao
                    If TblConsVendaPedido("Serie") <> "CT" Then
                        SQL = SQL + MSqlStr("NF") + ", " + Chr(13)                                          'Especie
                    Else
                        SQL = SQL + MSqlStr("CT") + ", " + Chr(13)                                          'Especie
                    End If
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoInicial
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoFinal
                    If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                        If TblConsVendaPedido("Serie") <> "CT" Then
                            SQL = SQL + MSqlStr(TblConsVendaPedido("Serie")) + ", " + Chr(13)               'Serie
                        Else
                            SQL = SQL + MSqlStr("UN") + ", " + Chr(13)                                      'Serie
                        End If
                    Else
                        SQL = SQL + MSqlStr("1") + ", " + Chr(13)                                          'Serie
                    End If
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'SubSerie
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Destinatario")) + ", " + Chr(13)               'Destinatario
                    SQL = SQL + MSqlStr(TblConsVendaPedido("TipoMovimento")) + ", " + Chr(13)              'TipoMovimento
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Decreto")) + ", " + Chr(13)                    'Decreto
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'NaturezaDip
                    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
                        SQL = SQL + MSqlStr(Left(TblConsVendaPedido("Cfop"), 1) + "929") + ", " + Chr(13)   'Cfop
                    Else
                        SQL = SQL + MSqlStr(TblConsVendaPedido("Cfop")) + ", " + Chr(13)                    'Cfop
                    End If
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Ciopi
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Referencia
                    SQL = SQL + MSqlStr(TblConsVendaPedido("UF")) + ", " + Chr(13)                         'UF
                    SQL = SQL + MSqlNum(TblConsVendaPedido("Contabil")) + ", " + Chr(13)             'ValorContabil
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsBase")) + ", " + Chr(13)             'BaseCalculoIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("Aliquota")) + ", " + Chr(13)             'AliquotaIcms
                    SQL = SQL + MSqlNum(Int(TblConsVendaPedido("IcmsImposto") * 100 + 0.5) / 100) + ", " + Chr(13)   'ImpostoIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsIsento")) + ", " + Chr(13)           'IsentasIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsOutras")) + ", " + Chr(13)           'OutrasIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsSt")) + ", " + Chr(13)               'IcmsST
                    COMPLEMENTO = 0
                    If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaPedido("IpiCredito"))
                    SQL = SQL + MSqlNum(COMPLEMENTO) + ", " + Chr(13)                               'Complemento
                    '**************************************************************************************************************
                    If TipoEmpresa = "I" Then
                        SQL = SQL + MSqlNum(TblConsVendaPedido("IpiBase")) + ", " + Chr(13)          'BaseCalculoIpi
                        If TblConsVendaPedido("IpiBase") <> 0 Then
                            AliquotaIpi = TblConsVendaPedido("IpiCredito") / TblConsVendaPedido("IpiBase") * 100
                        Else
                            AliquotaIpi = 0
                        End If
                        SQL = SQL + MSqlNum(AliquotaIpi) + ", " + Chr(13)                            'AliquotaIpi
                        SQL = SQL + MSqlNum(TblConsVendaPedido("IpiImposto")) + ", " + Chr(13)       'ImpostoIpi
                        SQL = SQL + MSqlNum(TblConsVendaPedido("IpiIsento")) + ", " + Chr(13)        'IsentasIpi
                        SQL = SQL + MSqlNum(TblConsVendaPedido("IpiOutras")) + ", " + Chr(13)        'OutrasIpi
                    Else
                        SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                    'BaseCalculoIpi
                        AliquotaIpi = 0
                        SQL = SQL + MSqlNum(AliquotaIpi) + ", " + Chr(13)                            'AliquotaIpi
                        SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                    'ImpostoIpi
                        SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                    'IsentasIpi
                        SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                    'OutrasIpi
                    End If
                    '**************************************************************************************************************
                    If Not (IsNull(TblConsVendaPedido("CanceladoOk"))) Then
                        SQL = SQL + MSqlStr("NOTA FISCAL CANCELADA") + ") " + Chr(13)                         'Observacao
                    Else
                        SQL = SQL + MSqlStr(" ") + ") " + Chr(13)                                             'Observacao
                    End If
                    AbreTabela.SqlSELECT (SQL)
                    TblConsVendaPedido.MoveNext
                Wend
                Set TblConsVendaPedido = Nothing
                FormName.Termometro.Value = FormName.Termometro.Max
            End If
        End If
        '**************************************************************************************************************
        'CFOP DIFERENTES DE 5102 E 6102
        '**************************************************************************************************************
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
        '**************************************************************************************************************
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " VendaPedido.Empresa IN ("
        For A = 0 To FormName.ListaEmpresaSelecionado.ListCount - 1
            If A <> 0 Then
                SQL = SQL + " , "
            End If
            SQL = SQL + MSqlStr(Left(FormName.ListaEmpresaSelecionado.List(A), 2))
        Next A
        SQL = SQL + " ) " + Chr(13)
        '**************************************************************************************************************
        If FormName.ListaCfopSelecionado.ListCount > 0 Then
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.Cfop IN ("
            Aw = 0
            For A = 0 To FormName.ListaCfopSelecionado.ListCount - 1
                If A <> 0 And Mid(FormName.ListaCfopSelecionado.List(A), 2, 3) = "929" Then
                    Aw = Aw + 1
                    If Aw > 1 Then
                        SQL = SQL + " , "
                    End If
                End If
                If Mid(FormName.ListaCfopSelecionado.List(A), 2, 3) = "929" Then
                    SQL = SQL + MSqlStr(Left(FormName.ListaCfopSelecionado.List(A), 4))
                End If
            Next A
            SQL = SQL + " ) " + Chr(13)
        End If
        '**************************************************************************************************************
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " VendaPedido.Nota IS NOT NULL" + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.Cfop >= " + MSqlStr("5000") + Chr(13)
        If VendasExclusivaEcf = True Or OptEcf(2).Value = False Then
            SQL = SQL + " AND    SUBSTR(VendaPedido.Cfop,2,3) NOT IN ("
            If VendasExclusivaEcf = True Then
                SQL = SQL + MSqlStr("102")
            End If
            If OptEcf(2).Value = False Then
                If VendasExclusivaEcf = True Then SQL = SQL + ","
                SQL = SQL + MSqlStr("929")
            End If
            SQL = SQL + ")" + Chr(13)
        End If
        SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
        SQL = SQL + " AND CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) <> 0 Then
            '**************************************************************************************************************
            FormName.Termometro.Visible = True
            FormName.Termometro.Min = 0
            FormName.Termometro.Value = 0
            FormName.Termometro.Max = TblCons(0) + 1
            '**************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " VendaPedido.Registro," + Chr(13)
            SQL = SQL + " VendaPedido.CanceladoOk," + Chr(13)
            SQL = SQL + " VendaPedido.UsuarioCadastro," + Chr(13)
            SQL = SQL + " VendaPedido.RegFiscal," + Chr(13)
            SQL = SQL + " VendaPedido.DataPedido," + Chr(13)
            SQL = SQL + " VendaPedido.Nota," + Chr(13)
            SQL = SQL + " VendaPedido.Serie," + Chr(13)
            SQL = SQL + " VendaPedido.Destinatario," + Chr(13)
            SQL = SQL + " VendaPedido.ValorContabil," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.Cfop," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.TipoMovimento," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.Decreto," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IcmsBase + VendaPedidoFiscais.IcmsIsento + VendaPedidoFiscais.IcmsOutras  + VendaPedidoFiscais.IpiCredito + VendaPedidoFiscais.IcmsSt AS Contabil " + " ," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IcmsBase," + Chr(13)
            '------------------------------------------------------
            '          DECODE PARA COMPLEMENTO DE ICMS
            '------------------------------------------------------
            SQL = SQL + " DECODE(VendaPedido.ValorContabil, 0, VendaPedido.Icms, VendaPedidoFiscais.IcmsImposto) As IcmsImposto," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.Aliquota," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IcmsIsento," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IcmsOutras," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IcmsSt," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiBase," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiImposto," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiCredito," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiIsento, " + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiOutras, " + Chr(13)
            SQL = SQL + " Cep.UF AS UF  " + Chr(13)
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
            '**************************************************************************************************************
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.Empresa IN ("
            For A = 0 To FormName.ListaEmpresaSelecionado.ListCount - 1
                If A <> 0 Then
                    SQL = SQL + " , "
                End If
                SQL = SQL + MSqlStr(Left(FormName.ListaEmpresaSelecionado.List(A), 2))
            Next A
            SQL = SQL + " ) " + Chr(13)
            '**************************************************************************************************************
            If FormName.ListaCfopSelecionado.ListCount > 0 Then
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " VendaPedidoFiscais.Cfop IN ("
                Aw = 0
                For A = 0 To FormName.ListaCfopSelecionado.ListCount - 1
                    If A <> 0 And Mid(FormName.ListaCfopSelecionado.List(A), 2, 3) = "929" Then
                        Aw = Aw + 1
                        If Aw > 1 Then
                            SQL = SQL + " , "
                        End If
                    End If
                    If Mid(FormName.ListaCfopSelecionado.List(A), 2, 3) = "929" Then
                        SQL = SQL + MSqlStr(Left(FormName.ListaCfopSelecionado.List(A), 4))
                    End If
                Next A
                SQL = SQL + " ) " + Chr(13)
            End If
            '**************************************************************************************************************
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.Nota IS NOT NULL" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.Cfop >= " + MSqlStr("5000") + Chr(13)
            If VendasExclusivaEcf = True Or OptEcf(2).Value = False Then
                SQL = SQL + " AND    SUBSTR(VendaPedido.Cfop,2,3) NOT IN ("
                If VendasExclusivaEcf = True Then
                    SQL = SQL + MSqlStr("102")
                End If
                If OptEcf(2).Value = False Then
                    If VendasExclusivaEcf = True Then SQL = SQL + ","
                    SQL = SQL + MSqlStr("929")
                End If
                SQL = SQL + ")" + Chr(13)
            End If
            SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
            SQL = SQL + " AND CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
            SQL = SQL + " ORDER BY VendaPedido.DataPedido, VendaPedido.Registro " + Chr(13)
            Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
            '**************************************************************************************************************
            If Not (TblConsVendaPedido.EOF) Then
                TblConsVendaPedido.MoveFirst
                '**********************************************************************************************************
                While Not (TblConsVendaPedido.EOF)
                    '******************************************************************************************************
                    FormName.Termometro.Value = FormName.Termometro.Value + 1
                    DoEvents
                    '******************************************************************************************************
                    SQL = "INSERT INTO LivSaidaTmp (" + Chr(13)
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
                    SQL = SQL + " Complemento, " + Chr(13)
                    SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                    SQL = SQL + " AliquotaIpi, " + Chr(13)
                    SQL = SQL + " ImpostoIpi, " + Chr(13)
                    SQL = SQL + " IsentasIpi, " + Chr(13)
                    SQL = SQL + " OutrasIpi, " + Chr(13)
                    SQL = SQL + " Observacao) " + Chr(13)
                    SQL = SQL + " VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Registro")) + ", " + Chr(13)                                 'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                          'Empresa
                    SQL = SQL + MSqlStr(TblConsVendaPedido("UsuarioCadastro")) + ", " + Chr(13)                          'Usuario
                    SQL = SQL + MSqlStr(TblConsVendaPedido("RegFiscal")) + ", " + Chr(13)                                'RegFiscal
                    MascTip = "##/##/####": MascCpo = TblConsVendaPedido("DataPedido"): Mascara
                    SQL = SQL + MascRetSql + ", " + Chr(13)                                                              'DataEmissao
                    If TblConsVendaPedido("Serie") <> "CT" Then
                        SQL = SQL + MSqlStr("NF") + ", " + Chr(13)                                                        'Especie
                    Else
                        SQL = SQL + MSqlStr("CT") + ", " + Chr(13)                                                        'Especie
                    End If
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                                     'NumeracaoInicial
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                                     'NumeracaoFinal
                    If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                        If TblConsVendaPedido("Serie") <> "CT" Then
                            SQL = SQL + MSqlStr(TblConsVendaPedido("Serie")) + ", " + Chr(13)                             'Serie
                        Else
                            SQL = SQL + MSqlStr("UN") + ", " + Chr(13)                                                    'Serie
                        End If
                    Else
                        SQL = SQL + MSqlStr("1") + ", " + Chr(13)                                                        'Serie
                    End If
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                                           'SubSerie
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Destinatario")) + ", " + Chr(13)                             'Destinatario
                    SQL = SQL + MSqlStr(TblConsVendaPedido("TipoMovimento")) + ", " + Chr(13)                            'TipoMovimento
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Decreto")) + ", " + Chr(13)                                  'Decreto
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                                           'NaturezaDip
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Cfop")) + ", " + Chr(13)                                      'Cfop
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                                           'Ciopi
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                                           'Referencia
                    SQL = SQL + MSqlStr(TblConsVendaPedido("UF")) + ", " + Chr(13)                                       'UF
                    SQL = SQL + MSqlNum(TblConsVendaPedido("Contabil")) + ", " + Chr(13)                                 'ValorContabil
                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                            'BaseCalculoIcms
                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                            'AliquotaIcms
                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                            'ImpostoIcms
                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                            'IsentasIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("Contabil")) + ", " + Chr(13)                                 'OutrasIcms
                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                            'IcmsST
                    COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaPedido("IpiCredito"))
                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                            'Complemento
                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                            'BaseCalculoIpi
                    AliquotaIpi = 0
                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                            'AliquotaIpi
                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                            'ImpostoIpi
                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                            'IsentasIpi
                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                            'OutrasIpi
                    If Not (IsNull(TblConsVendaPedido("CanceladoOk"))) Then
                        SQL = SQL + MSqlStr("NOTA FISCAL CANCELADA") + ") " + Chr(13)                                     'Observacao
                    Else
                        SQL = SQL + MSqlStr(" ") + ") " + Chr(13)                                                         'Observacao
                    End If
                    AbreTabela.SqlSELECT (SQL)
                    TblConsVendaPedido.MoveNext
                Wend
            End If
            Set TblConsVendaPedido = Nothing
            FormName.Termometro.Value = FormName.Termometro.Max
        End If
    End If
End Sub
Private Sub CarregaCfop()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaCfop.Clear
    ListaCfopSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT Cfop FROM LivSaidaTmp GROUP BY Cfop"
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
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CarregaTipoMovimento()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    '****************************************************************************************************************************
    If ListaCfopSelecionado.ListCount = 0 Then GoTo 100
    '****************************************************************************************************************************
    SQL = "SELECT TipoMovimento FROM LivSaidaTmp"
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
    '****************************************************************************************************************************
100
    Screen.MousePointer = 0
End Sub
Private Sub CarregaDecreto()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaDecreto.Clear
    ListaDecretoSelecionado.Clear
    '****************************************************************************************************************************
    If ListaTipoMovimentoSelecionado.ListCount = 0 Then GoTo 100
    '****************************************************************************************************************************
    SQL = "SELECT Decreto FROM LivSaidaTmp"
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
            If Not (TblConsDep.EOF) Then
                ListaDecreto.AddItem (TblCons("Decreto") + "-" + TblConsDep("Descricao"))
            Else
                MsgBox "Decreto " + TblCons("Decreto") + " Não Cadastrado", vbExclamation, "Atenção !!!"
            End If
            Set TblConsDep = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
100
    Screen.MousePointer = 0
End Sub
Private Sub CarregaDestinatario()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaDestinatario.Clear
    ListaDestinatarioSelecionado.Clear
    '****************************************************************************************************************************
    If ListaDecretoSelecionado.ListCount = 0 Then GoTo 100
    '****************************************************************************************************************************
    SQL = "SELECT Destinatario FROM LivSaidaTmp " + Chr(13)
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
    '****************************************************************************************************************************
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
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    ListaDestinatario.Clear
    ListaDestinatarioSelecionado.Clear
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
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    ListaDestinatario.Clear
    ListaDestinatarioSelecionado.Clear
    ListaCfopSelecionado.SetFocus
End Sub
Private Sub CmdTodosCfop_Click()
    For A = 0 To ListaCfop.ListCount - 1
        ListaCfopSelecionado.AddItem (ListaCfop.List(A))
    Next A
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    ListaDestinatario.Clear
    ListaDestinatarioSelecionado.Clear
    ListaCfop.Clear
    ListaCfopSelecionado.SetFocus
End Sub
Private Sub CmdNenhumCfop_Click()
    For A = 0 To ListaCfopSelecionado.ListCount - 1
        ListaCfop.AddItem (ListaCfopSelecionado.List(A))
    Next A
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    ListaDestinatario.Clear
    ListaDestinatarioSelecionado.Clear
    ListaCfopSelecionado.Clear
    ListaCfop.SetFocus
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
Private Sub CmdImpCancel_Click()
    Unload Me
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
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
