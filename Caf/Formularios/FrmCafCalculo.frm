VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.Form FrmCafCalculo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Calculo da Correção / Depreciação e Correção da Depreciação ..."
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
   Icon            =   "FrmCafCalculo.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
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
      Begin VB.CommandButton CmdSaldo 
         Caption         =   "&Carga do Saldo Inicial"
         Height          =   900
         Left            =   5670
         Picture         =   "FrmCafCalculo.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Carga do Saldo Inicial"
         Top             =   5100
         Width           =   2000
      End
      Begin VB.CommandButton CmdAjustar 
         Caption         =   "&Ajustar Saldos Razão"
         Height          =   900
         Left            =   3660
         Picture         =   "FrmCafCalculo.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Ajustar Saldos"
         Top             =   5100
         Width           =   2000
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   900
         Left            =   7680
         Picture         =   "FrmCafCalculo.frx":149E
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   5100
         Width           =   3000
      End
      Begin VB.CommandButton CmdOK 
         Caption         =   "&Calcular"
         Height          =   900
         Left            =   650
         Picture         =   "FrmCafCalculo.frx":17A8
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   5100
         Width           =   3000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   4515
         Left            =   650
         TabIndex        =   1
         Top             =   270
         Width           =   10005
         _Version        =   65536
         _ExtentX        =   17648
         _ExtentY        =   7964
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
         Begin VB.TextBox TxtDataBase 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   4600
            MaxLength       =   7
            TabIndex        =   10
            Top             =   2340
            Width           =   1600
         End
         Begin VB.ListBox ListaEmpresa 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   178
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1530
            Left            =   500
            Sorted          =   -1  'True
            TabIndex        =   8
            Top             =   2370
            Width           =   3000
         End
         Begin MSComctlLib.ProgressBar Termometro 
            Height          =   255
            Left            =   50
            TabIndex        =   6
            Top             =   4110
            Width           =   9915
            _ExtentX        =   17489
            _ExtentY        =   450
            _Version        =   393216
            Appearance      =   1
            Scrolling       =   1
         End
         Begin VB.Label LblOk 
            Alignment       =   2  'Center
            BackColor       =   &H000000FF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "01/2000"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   20.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H0000FFFF&
            Height          =   495
            Left            =   4600
            TabIndex        =   13
            Top             =   3460
            Width           =   1605
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H000000FF&
            Caption         =   "Calculando"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H0000FFFF&
            Height          =   195
            Left            =   4600
            TabIndex        =   12
            Top             =   3240
            Width           =   1605
         End
         Begin VB.Image Image2 
            Height          =   1500
            Left            =   7410
            Picture         =   "FrmCafCalculo.frx":1AB2
            Stretch         =   -1  'True
            Top             =   2220
            Width           =   1500
         End
         Begin VB.Label LblDataBase 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "Ult.Mes Calculado"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   195
            Left            =   4600
            TabIndex        =   11
            Top             =   2130
            Width           =   1600
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESA"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   178
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   500
            TabIndex        =   9
            Top             =   2130
            Width           =   3000
         End
         Begin VB.Label LblMens 
            Alignment       =   2  'Center
            Caption         =   "EMPRESA        ULTIMO MÊS CALCULADO "
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   13.5
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   1665
            Left            =   240
            TabIndex        =   7
            Top             =   330
            Width           =   9555
         End
      End
   End
End
Attribute VB_Name = "FrmCafCalculo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim UltimoMes As String
Dim EmpresaBasica As String
Private Sub Form_Load()
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    CarregaEmpresa
    '****************************************************************************************************************************
    EmpresaBasica = TblWorkEmp("Empresa")
    '****************************************************************************************************************************
    Dim FormsAberto As Form
    Dim Formulario As String
    For Tentativa = 1 To Forms.Count
    On Error Resume Next
    For A = 0 To Forms.Count
        Set FormsAberto = Forms(A)
        Formulario = UCase(Forms(A).Name)
            If Not (Left(Formulario, 3) = "MDI" Or Formulario = UCase(Me.Name)) Then
                Unload FormsAberto
            End If
        Next A
        On Error GoTo 0
    Next Tentativa
    DatasCalculo
   
End Sub
Private Sub DatasCalculo()
    '****************************************************************************************************************************
    SQL = "SELECT Max(SUBSTR(MesAno,4,4)||SUBSTR(MesAno,1,2)) AS DataCalculo FROM CafBensCalc " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCons("DataCalculo"))) Then
        UltimoMes = Right(TblCons("DataCalculo"), 2) + "/" + Left(TblCons("DataCalculo"), 4)
    Else
        UltimoMes = Right(MDataUlt(MDataAnt(Format(TblWorkEmp("Data"), "MM/YYYY"))), 7)
    End If
    '****************************************************************************************************************************
    TxtDataBase = UltimoMes
    LblOk = Format(TblWorkEmp("Data"), "MM/YYYY")
    '****************************************************************************************************************************
    LblMens = " EMPRESA : " + EmpresaBasica + "      ULTIMO MÊS CALCULADO : " + UltimoMes + vbCrLf + vbCrLf
    Set TblCons = Nothing
    Termometro.Visible = False
    '****************************************************************************************************************************
    MesAnterior = Format(CDate("01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")) - 1, "MM/YYYY")
    MesAtual = Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CafUfir " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica)
    SQL = SQL + " AND MesAno  =  " + MSqlStr(MesAnterior)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Screen.MousePointer = 0
        MsgBox "Não Cadastrado UFIR para o Mês :" + MesAnterior + " para a empresa " + EmpresaBasica, vbCritical, "Atenção !!!"
        Set TblCons = Nothing
        Exit Sub
    Else
        MascTip = "9999999.99#,####": MascCpo = TblCons("Valor"): Mascara: VrUfirMesAnterior = MascRet
        MascTip = "9999999.99#,####": MascCpo = TblCons("ValorDepreciacao"): Mascara: VrUfirMesAnteriorDepr = MascRet
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CafUfir " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica) + Chr(13)
    SQL = SQL + " AND MesAno  =  " + MSqlStr(MesAtual)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Screen.MousePointer = 0
        MsgBox "Não Cadastrado UFIR para o Mês :" + MesAtual, vbCritical, "Atenção !!!"
        Set TblCons = Nothing
        Exit Sub
    Else
        MascTip = "9999999.99#,####": MascCpo = TblCons("Valor"): Mascara: VrUfirMesAtual = MascRet
        MascTip = "9999999.99#,####": MascCpo = TblCons("ValorDepreciacao"): Mascara: VrUfirMesAtualDepr = MascRet
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LblMens = LblMens + "UFIR PARA : " + MesAnterior + VrUfirMesAnterior + "   " + VrUfirMesAnteriorDepr + vbCrLf
    LblMens = LblMens + "UFIR PARA : " + MesAtual + VrUfirMesAtual + "   " + VrUfirMesAtualDepr
    '****************************************************************************************************************************
    DoEvents
End Sub
'*********************************************************************************************************************************
'************************************************** EMPRESA **********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaEmpresa()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Fantasia " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadEmpresa " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT Empresa FROM CafBens " + Chr(13)
    SQL = SQL + "            )" + Chr(13)
    SQL = SQL + " GROUP BY Codigo,Fantasia"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaEmpresa.AddItem (TblCons("Codigo") + " " + Left(TblCons("Fantasia") + Space(30), 30))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    For A = 0 To ListaEmpresa.ListCount - 1
        If Left(ListaEmpresa.List(A), 2) = TblWorkEmp("Empresa") Then
           ListaEmpresa.ListIndex = A
           Exit For
        End If
    Next A
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub ListaEmpresa_Click()
    EmpresaBasica = Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)
    DatasCalculo
End Sub
Private Sub CmdOk_Click()
    '****************************************************************************************************************************
    '  QUALQUER ALTERAÇÃO NESTA SUB - COMPARAR COM WINMERGE
    '             Private Sub Calcular do FrmCafBens
    '             Private Sub CmdOk do FrmCafCalculo
    '****************************************************************************************************************************
    Me.Caption = "Calculo ..."
    '****************************************************************************************************************************
    CmdAjustar.Enabled = False
    CmdSaldo.Enabled = False
    CmdOk.Enabled = False
    CmdCancel.Enabled = False
    '****************************************************************************************************************************
    Dim VrUfirMesAtual As Double
    Dim VrUfirMesAnterior As Double
    Dim VrUfirMesAtualDepr As Double
    Dim VrUfirMesAnteriorDepr As Double
    Dim VrMesAquisicao As Double
    Dim UfirMesAquisicao As Double
    Dim VrMesBaixa As Double
    Dim UfirMesBaixa As Double
    Dim VrMesBaixaDepr As Double
    Dim UfirMesBaixaDepr As Double
    Dim VrMesCorr As Double
    Dim VrMesDepr As Double
    Dim QtUfirMesDeprBens As Double
    Dim VrMesCDepr As Double
    Dim VrAtualBens As Double
    Dim QtUfirBaseBens As Double
    Dim VrCorrecaoBens As Double
    Dim VrDepreciacaoBens As Double
    Dim QtUfirDepreciacaoBens As Double
    Dim VrCorrecaoDeprBens As Double
    '****************************************************************************************************************************
    Dim Sinal As Double
    '****************************************************************************************************************************
    MesAnterior = Format(CDate("01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")) - 1, "MM/YYYY")
    MesAtual = Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    ProximoMes = Format(CDate("01/" + Format(CDate(UltimoMes), "MM/YYYY")) + 40, "MM/YYYY")
    '****************************************************************************************************************************
    If UltimoMes <> MesAnterior Then
        Me.Hide
        MsgBox "Obrigatorio Calcular o Mês :" + ProximoMes, vbCritical, "Atenção !!!"
        Me.Show
        FrmMnuWorkEmp.Show
        Unload Me
        Exit Sub
    End If
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CafUfir " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica)
    SQL = SQL + " AND MesAno  =  " + MSqlStr(MesAnterior)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Screen.MousePointer = 0
        MsgBox "Não Cadastrado UFIR para o Mês :" + MesAnterior, vbCritical, "Atenção !!!"
        Set TblCons = Nothing
        Exit Sub
    Else
        MascTip = "9999999.99#,####": MascCpo = TblCons("Valor"): Mascara: VrUfirMesAnterior = MascRet
        MascTip = "9999999.99#,####": MascCpo = TblCons("ValorDepreciacao"): Mascara: VrUfirMesAnteriorDepr = MascRet
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CafUfir " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica)
    SQL = SQL + " AND MesAno  =  " + MSqlStr(MesAtual)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Screen.MousePointer = 0
        MsgBox "Não Cadastrado UFIR para o Mês :" + MesAtual, vbCritical, "Atenção !!!"
        Set TblCons = Nothing
        Exit Sub
    Else
        MascTip = "9999999.99#,####": MascCpo = TblCons("Valor"): Mascara: VrUfirMesAtual = MascRet
        MascTip = "9999999.99#,####": MascCpo = TblCons("ValorDepreciacao"): Mascara: VrUfirMesAtualDepr = MascRet
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " DELETE CafBensCalc " + Chr(13)
    SQL = SQL + " WHERE MesAno = " + MSqlStr(MesAtual) + Chr(13)
    SQL = SQL + " AND   Empresa  =  " + MSqlStr(EmpresaBasica)
    AbreTabela.SqlSELECT (SQL)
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
    SQL = "SELECT COUNT(*) FROM CafBens " + Chr(13)
    SQL = SQL + " WHERE Empresa  =  " + MSqlStr(EmpresaBasica) + Chr(13)
    SQL = SQL + " AND   DataBase <= " + DataFinSql + Chr(13)
    SQL = SQL + " AND   (DataBaixa BETWEEN  " + DataIniSql + " AND " + DataFinSql + Chr(13)
    SQL = SQL + " OR    DataBaixa IS Null)"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Max = TblCons(0) + 1
    Termometro.Value = 0
    '****************************************************************************************************************************
    SQL = " UPDATE CafBens SET UfirBase = VrBase /VrUfirBase"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CafBens " + Chr(13)
    SQL = SQL + " WHERE Empresa  =  " + MSqlStr(EmpresaBasica) + Chr(13)
    SQL = SQL + " AND   DataBase <= " + DataFinSql + Chr(13)
    SQL = SQL + " AND  (DataBaixa >= " + DataIniSql + Chr(13)
    SQL = SQL + "       OR  DataBaixa IS NULL" + Chr(13)
    SQL = SQL + "      )" + Chr(13)
   'SQL = SQL + " AND Registro = '0400000-00'" + Chr(13)   ' PARA TESTE DESMARQUE
    SQL = SQL + " ORDER BY Registro "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '********************************************************************************************************************
            If Termometro.Value < Termometro.Max Then Termometro.Value = Termometro.Value + 1
            '********************************************************************************************************************
            Me.Caption = Titulo + "    REGISTRO : " + TblCons("Registro")
            DoEvents
            '********************************************************************************************************************
            SQL = "SELECT * FROM CafUfir " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica)
            SQL = SQL + " AND MesAno  =  " + AspTip + Format(TblCons("DataBase"), "MM/YYYY") + AspTip
            Set TblConsUfir = AbreTabela.SqlSELECT(SQL)
            If TblConsUfir.EOF Then
                Me.Hide
                Screen.MousePointer = 0
                MsgBox UCase("Não Cadastrado Ufir da Aquisição para a Empresa : " + EmpresaBasica + Chr(13) + Chr(13) + "       REGISTRO : " + TblCons("Registro") + "     Data Base : " + Format(TblCons("DataBase"), "MM/YYYY")), vbCritical, "Atenção  ! ! !"
                '****************************************************************************************************************************
                Arquivo.RollbackTrans
                '****************************************************************************************************************************
                Exit Sub
            End If
            VrUfirMesAno = TblConsUfir("Valor")
            VrUfirDeprMesAno = TblConsUfir("ValorDepreciacao")
            Set TblConsUfir = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            Sinal = 1: If TblCons("VrBase") < 0 Then Sinal = -1
            '********************************************************************************************************************
            Registro = TblCons("Registro")                                                             ' REGISTRO
            Classe = TblCons("Classe")                                                                 ' CLASSE
            Empresa = TblCons("Empresa")                                                               ' EMPRESA
            DataBase = TblCons("DataBase")                                                             ' DataBase
            DataBaixa = TblCons("DataBaixa")                                                           ' DATABAIXA
            Taxa = TblCons("Taxa")                                                                     ' TAXA
             
            VrOriginalBens = TblCons("VrOriginal")                                                     ' VRORIGINALBENS
            VrBaseBens = TblCons("VrBase")                                                             ' VRBASEBENS
            QtUfirBaseBens = Round(VrBaseBens / TblCons("VrUfirBase"), 4)                              ' UFIRBASE
          
          
            
            VrUfirBaseBens = VrUfirMesAno                                                              ' VRUFIRBASE
            VrUfirBaseDeprBens = VrUfirDeprMesAno                                                      ' VRUFIRBASEDEPR
            
            
            
            QtUfirDepreciacaoBens = TblCons("UfirDepreciacao")
            
            If Sinal = 1 Then
                If Abs(QtUfirDepreciacaoBens) > Abs(QtUfirBaseBens) Then QtUfirDepreciacaoBens = QtUfirBaseBens ' UFIRDEPRECIACAO
            Else
                If QtUfirDepreciacaoBens < QtUfirBaseBens Then QtUfirDepreciacaoBens = QtUfirBaseBens ' UFIRDEPRECIACAO
            End If
            QtUfirAtual = QtUfirBaseBens - QtUfirDepreciacaoBens                                       ' UFIRATUAL
            
            VrCorrecaoBens = TblCons("VrCorrecao")                                                     ' VRCORRECAO
            VrDepreciacaoBens = TblCons("VrDepreciacao")                                               ' VRDEPRECIACAO
            VrCorrecaoDeprBens = TblCons("VrCorrecaoDepr")                                             ' VRCORRECAODEPR
            VrAtualBens = VrBaseBens + VrCorrecaoBens - VrDepreciacaoBens - VrCorrecaoDeprBens         ' VRATUAL
            
            '********************************************************************************************************************
            VrAnteriorBase = TblCons("VrAtual")
            UfirAnteriorBase = TblCons("UfirAtual")
            
            VrAnteriorCorr = VrCorrecaoBens
            UfirAnteriorCorr = 0
            
            VrAnteriorDepr = VrDepreciacaoBens
            UfirAnteriorDepr = QtUfirDepreciacaoBens
            
            VrAnteriorCDepr = VrCorrecaoDeprBens
            UfirAnteriorCDepr = 0
            
            VrAtualBase = VrAnteriorBase
            UfirAtualBase = QtUfirAnteriorBase
            
            VrAtualCorr = VrAnteriorCorr
            UfirAtualCorr = QtUfirAnteriorCorr
            
            VrAtualDepr = VrAnteriorDepr
            UfirAtualDepr = QtUfirAnteriorDepr
            
            VrAtualCDepr = VrAnteriorCDepr
            UfirAtualCDepr = QtUfirAnteriorCDepr
            
            
            VrMesAquisicao = 0
            UfirMesAquisicao = 0
            
            VrMesBaixa = 0
            UfirMesBaixa = 0
            
            VrMesBaixaDepr = 0
            UfirMesBaixaDepr = 0
            
            VrMesCorr = 0
            UFIRMESCORR = 0
            
            VrMesDepr = 0
            UfirMesDepr = 0
            
            VrMesCDepr = 0
            UfirMesCdepr = 0
            
            VrAtualBase = 0
            UfirAtualBase = 0
            
            VrAtualCorr = 0
            UfirAtualCorr = 0
            
            VrAtualDepr = 0
            UfirAtualDepr = 0
            
            
            '********************************************************************************************************************
            'INSERINDO O SALDO DO Mes ATUAL
            '********************************************************************************************************************
            SQL = "INSERT INTO CafBensCalc (" + Chr(13)
            SQL = SQL + " Registro ," + Chr(13)
            SQL = SQL + " Data ," + Chr(13)
            SQL = SQL + " Classe ," + Chr(13)
            SQL = SQL + " Empresa ," + Chr(13)
            SQL = SQL + " MesAno ," + Chr(13)
            
            SQL = SQL + " VrAnteriorBase," + Chr(13)
            SQL = SQL + " UfirAnteriorBase," + Chr(13)
            
            SQL = SQL + " VrAnteriorCorr," + Chr(13)
            SQL = SQL + " UfirAnteriorCorr," + Chr(13)
            
            SQL = SQL + " VrAnteriorDepr," + Chr(13)
            SQL = SQL + " UfirAnteriorDepr," + Chr(13)
            
            SQL = SQL + " VrAnteriorCDepr," + Chr(13)
            SQL = SQL + " UfirAnteriorCDepr," + Chr(13)
            
            SQL = SQL + " VrMesAquisicao," + Chr(13)
            SQL = SQL + " UfirMesAquisicao," + Chr(13)
            
            SQL = SQL + " VrMesBaixa," + Chr(13)
            SQL = SQL + " UfirMesBaixa," + Chr(13)
            
            SQL = SQL + " VrMesBaixaDepr," + Chr(13)
            SQL = SQL + " UfirMesBaixaDepr ," + Chr(13)
            
            SQL = SQL + " VrMesCorr," + Chr(13)
            SQL = SQL + " UfirMesCorr," + Chr(13)
            
            SQL = SQL + " VrMesDepr," + Chr(13)
            SQL = SQL + " UfirMesDepr," + Chr(13)
            
            SQL = SQL + " VrMesCDepr," + Chr(13)
            SQL = SQL + " UfirMesCDepr," + Chr(13)
            
            SQL = SQL + " VrAtualBase," + Chr(13)
            SQL = SQL + " UfirAtualBase," + Chr(13)
            
            SQL = SQL + " VrAtualCorr," + Chr(13)
            SQL = SQL + " UfirAtualCorr," + Chr(13)
            
            SQL = SQL + " VrAtualDepr," + Chr(13)
            SQL = SQL + " UfirAtualDepr," + Chr(13)
            
            SQL = SQL + " VrAtualCDepr," + Chr(13)
            SQL = SQL + " UfirAtualCDepr)" + Chr(13)
            
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                           'Registro
            SQL = SQL + MSqlDat("01/" + MesAtual) + ", " + Chr(13)                  'Data
            SQL = SQL + MSqlStr(Classe) + "," + Chr(13)                             'Classe
            SQL = SQL + MSqlStr(Empresa) + "," + Chr(13)                            'Empresa
            SQL = SQL + MSqlStr(MesAtual) + "," + Chr(13)                           'MesAno
            
            SQL = SQL + MSqlNum(VrAnteriorBase) + "," + Chr(13)                     'VrAnteriorBase
            SQL = SQL + MSqlNum(UfirAnteriorBase) + "," + Chr(13)                   'UfirAnteriorBase
            
            SQL = SQL + MSqlNum(VrAnteriorCorr) + "," + Chr(13)                     'VrAnteriorCorr
            SQL = SQL + MSqlNum(UfirAnteriorCorr) + "," + Chr(13)                   'UfirAnteriorCorr
            
            SQL = SQL + MSqlNum(VrAnteriorDepr) + "," + Chr(13)                     'VrAnteriorDepr
            SQL = SQL + MSqlNum(UfirAnteriorDepr) + "," + Chr(13)                   'UfirAnteriorDepr
            
            SQL = SQL + MSqlNum(VrAnteriorCDepr) + "," + Chr(13)                    'VrAnteriorCDepr
            SQL = SQL + MSqlNum(UfirAnteriorCDepr) + "," + Chr(13)                  'UfirAnteriorCDepr
            
            SQL = SQL + MSqlNum(VrMesAquisicao) + "," + Chr(13)                     'VrMesAquisicao
            SQL = SQL + MSqlNum(UfirMesAquisicao) + "," + Chr(13)                   'UfirMesAquisicao
            
            SQL = SQL + MSqlNum(VrMesBaixa) + "," + Chr(13)                         'VrMesBaixa
            SQL = SQL + MSqlNum(UfirMesBaixa) + "," + Chr(13)                       'UfirMesBaixa
            
            SQL = SQL + MSqlNum(VrMesBaixaDepr) + "," + Chr(13)                     'VrMesBaixaDepr
            SQL = SQL + MSqlNum(UfirMesBaixaDepr) + "," + Chr(13)                   'UfirMesBaixaDepr
                        
            SQL = SQL + MSqlNum(VrMesCorr) + "," + Chr(13)                          'VrMesCorr
            SQL = SQL + MSqlNum(UFIRMESCORR) + "," + Chr(13)                        'UfirMesCorr
                        
            SQL = SQL + MSqlNum(VrMesDepr) + "," + Chr(13)                          'VrMesDepr
            SQL = SQL + MSqlNum(UfirMesDepr) + "," + Chr(13)                        'UfirMesDepr
            
            SQL = SQL + MSqlNum(VrMesCDepr) + "," + Chr(13)                         'VrMesCDepr
            SQL = SQL + MSqlNum(UfirMesCdepr) + "," + Chr(13)                       'UfirMesCDepr
                        
            SQL = SQL + MSqlNum(VrAnteriorBase) + "," + Chr(13)                     'VrAtualBase
            SQL = SQL + MSqlNum(UfirAnteriorBase) + "," + Chr(13)                   'UfirAtualBase
                        
            SQL = SQL + MSqlNum(VrAnteriorCorr) + "," + Chr(13)                     'VrAtualCorr
            SQL = SQL + MSqlNum(UfirAnteriorCorr) + "," + Chr(13)                   'UfirAtualCorr
            
            SQL = SQL + MSqlNum(VrAnteriorDepr) + "," + Chr(13)                     'VrAtualDepr
            SQL = SQL + MSqlNum(UfirAnteriorDepr) + "," + Chr(13)                   'UfirAtualDepr
            
            SQL = SQL + MSqlNum(VrAnteriorCDepr) + "," + Chr(13)                    'VrAtualCDepr
            SQL = SQL + MSqlNum(UfirAnteriorCDepr) + ") "                           'UfirAtualCDepr
            
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            'DIAS DE CALCULO
            '********************************************************************************************************************
            If Not (IsNull(DataBaixa)) And Format(DataBaixa, "MM/YYYY") = MesAtual Then
                DiasCalc = Val(Left(Format(CDate(DataBaixa), "DD/MM/YYYY"), 2))
            Else
                If CDate(DataBase) <= CDate("01/" + MesAtual) Then
                    DiasCalc = 30
                Else
                    DiasCalc = 30 - Val(Left(Format(CDate(DataBase), "DD/MM/YYYY"), 2))
                End If
            End If
            If DiasCalc < 1 Then DiasCalc = 0
            If DiasCalc > 30 Then DiasCalc = 30
            If DiasCalc >= 28 And Left(MesAtual, 2) = "03" Then DiasCalc = 30
            '********************************************************************************************************************
            'VR.CORREÇÃO
            '********************************************************************************************************************
            If VrUfirMesAtualDepr <> VrUfirMesAnterior Then
                VrMesCorr = Round((((QtUfirBaseBens * VrUfirMesAtualDepr) - (QtUfirBaseBens * VrUfirMesAnterior)) / 30 * DiasCalc), 2)
            Else
                VrMesCorr = 0
            End If
            VrCorrecaoBens = VrCorrecaoBens + VrMesCorr
            '********************************************************************************************************************
            'UFIR DEPRECIACAO
            '********************************************************************************************************************
            If Taxa <> 0 Then
                QtUfirMesDeprBens = Round((QtUfirBaseBens * Taxa / 100 / 12) / 30 * DiasCalc, 4)
                QtUfirDepreciacaoBensOk = QtUfirDepreciacaoBens
            Else
                QtUfirMesDeprBens = 0
                QtUfirDepreciacaoBensOk = 0
                
            End If
            QtUfirDepreciacaoBens = QtUfirDepreciacaoBens + QtUfirMesDeprBens
            '********************************************************************************************************************
            '100% DEPRECIACAO
            '********************************************************************************************************************
            If Sinal = 1 Then
                If QtUfirDepreciacaoBens > QtUfirBaseBens Then
                    QtUfirDepreciacaoBens = QtUfirBaseBens
                    QtUfirMesDeprBens = QtUfirDepreciacaoBens - QtUfirDepreciacaoBensOk
                    VrMesDepr = Round(QtUfirMesDeprBens * VrUfirMesAtual, 2)
                End If
            Else
                If QtUfirDepreciacaoBens < QtUfirBaseBens Then
                    QtUfirDepreciacaoBens = QtUfirBaseBens
                    QtUfirMesDeprBens = QtUfirDepreciacaoBens - QtUfirDepreciacaoBensOk
                    VrMesDepr = Round(QtUfirMesDeprBens * VrUfirMesAtual, 2)
                End If
            End If
            '********************************************************************************************************************
            'VR.DEPRECIACAO
            '********************************************************************************************************************
            VrMesDepr = Round(QtUfirMesDeprBens * VrUfirMesAtual, 2)
            VrDepreciacaoBens = VrDepreciacaoBens + VrMesDepr
            '********************************************************************************************************************
            'VR.CORREÇÃO DEPRECIACAO
            '********************************************************************************************************************
            If VrUfirMesAtual <> VrUfirMesAnteriorDepr Then
               VrMesCDepr = Round((((QtUfirDepreciacaoBens * VrUfirMesAtual) - (QtUfirDepreciacaoBens * VrUfirMesAnteriorDepr)) / 30 * DiasCalc), 2)
            Else
               VrMesCDepr = 0
            End If
            VrCorrecaoDeprBens = VrCorrecaoDeprBens + VrMesCDepr
            '********************************************************************************************************************
            'SALDO
            '********************************************************************************************************************
            If Sinal = 1 Then
                If VrBaseBens + VrCorrecaoBens - VrDepreciacaoBens - VrCorrecaoDeprBens < 0 Then
                   VrDepreciacaoBens = VrDepreciacaoBens - (VrBaseBens + VrCorrecaoBens - VrDepreciacaoBens - VrCorrecaoDeprBens)
                End If
            Else
                If VrBaseBens + VrCorrecaoBens - VrDepreciacaoBens - VrCorrecaoDeprBens > 0 Then
                   VrDepreciacaoBens = VrDepreciacaoBens - (VrBaseBens + VrCorrecaoBens - VrDepreciacaoBens - VrCorrecaoDeprBens)
                End If
            End If
            '********************************************************************************************************************
            VrAtualBens = VrBaseBens + VrCorrecaoBens - VrDepreciacaoBens - VrCorrecaoDeprBens
            '********************************************************************************************************************
            QtUfirBaseBens = QtUfirBaseBens - QtUfirDepreciacaoBens
            '********************************************************************************************************************
            'AJUSTE DA CORREÇÃO DA DEPRECIAÇÃO BASEANDO NA DIFERENÇA
            '********************************************************************************************************************
            VrBensPelaUfir = Round(QtUfirBaseBens * VrUfirMesAtual, 2)
            '********************************************************************************************************************
            VrDifPelaUfir = VrAtualBens - VrBensPelaUfir
            '********************************************************************************************************************
            VrDepreciacaoBens = VrDepreciacaoBens + VrDifPelaUfir
            '********************************************************************************************************************
            VrAtualBens = VrBaseBens + VrCorrecaoBens - VrDepreciacaoBens - VrCorrecaoDeprBens
            '********************************************************************************************************************
            'AQUISIÇÃO NO Mes
            '********************************************************************************************************************
            VrMesAquisicao = 0: UfirMesAquisicao = 0
            If Format(CDate(DataBase), "MM/YYYY") = Format(TblWorkEmp("Data"), "MM/YYYY") Then
                VrMesAquisicao = VrBaseBens
                UfirMesAquisicao = QtUfirBaseBens
            End If
            '********************************************************************************************************************
            'BAIXA NO Mes
            '********************************************************************************************************************
            VrMesBaixa = 0: UfirMesBaixa = 0
            VrMesBaixaDepr = 0: UfirMesBaixaDepr = 0
            If Not (IsNull(DataBaixa)) Then
                If Format(CDate(DataBaixa), "MM/YYYY") = Format(TblWorkEmp("Data"), "MM/YYYY") Then
                    VrMesBaixa = VrBaseBens
                    UfirMesBaixa = QtUfirBaseBens
                    VrMesBaixaDepr = VrDepreciacaoBens + VrCorrecaoDeprBens
                    UfirMesBaixaDepr = QtUfirMesDeprBens
                End If
            End If
            '********************************************************************************************************************
            'AJUSTANDO
            '********************************************************************************************************************
            SQL = "UPDATE CafBensCalc SET " + Chr(13)
            
            SQL = SQL + " VrMesAquisicao = " + MSqlNum(VrMesAquisicao) + ", " + Chr(13)                                         'VrMesAquisicao
            SQL = SQL + " UfirMesAquisicao = " + MSqlNum(UfirMesAquisicao) + ", " + Chr(13)                                     'UfirMesAquisicao
            
            SQL = SQL + " VrMesBaixa = " + MSqlNum(VrMesBaixa) + ", " + Chr(13)                                                 'VrMesBaixa
            SQL = SQL + " UfirMesBaixa = " + MSqlNum(UfirMesBaixa) + ", " + Chr(13)                                             'UfirMesBaixa
            
            SQL = SQL + " VrMesBaixaDepr = " + MSqlNum(VrMesBaixaDepr) + ", " + Chr(13)                                         'VrMesBaixaDepr
            SQL = SQL + " UfirMesBaixaDepr = " + MSqlNum(UfirMesBaixaDepr) + ", " + Chr(13)                                     'UfirMesBaixa
            
            SQL = SQL + " VrMesCorr = " + MSqlNum(VrMesCorr) + ", " + Chr(13)                                                   'VrMesCorr
            SQL = SQL + " UfirMesCorr = " + MSqlNum(VrMesCorr / VrUfirBaseBens) + ", " + Chr(13)                                'UfirMesCorr
            
            SQL = SQL + " VrMesDepr = " + MSqlNum(VrMesDepr) + ", " + Chr(13)                                                   'VrMesDepr
            SQL = SQL + " UfirMesDepr = " + MSqlNum(VrMesDepr / VrUfirBaseDeprBens) + ", " + Chr(13)                            'UfirMesDepr
            
            SQL = SQL + " VrMesCDepr = " + MSqlNum(VrMesCDepr) + ", " + Chr(13)                                                 'VrMesCDepr
            SQL = SQL + " UfirMesCDepr = " + MSqlNum(VrMesCDepr / VrUfirBaseDeprBens) + ", " + Chr(13)                          'UfirMesCDepr
              
            SQL = SQL + " VrAtualBase = " + MSqlNum(VrAtualBens) + ", " + Chr(13)                                               'VrAtualBase
            SQL = SQL + " UfirAtualBase = " + MSqlNum(QtUfirBaseBens) + ", " + Chr(13)                                          'UfirAtual
            
            SQL = SQL + " VrAtualCorr = " + MSqlNum(VrAnteriorCorr + VrCorrecaoBens) + ", " + Chr(13)                           'VrAtualCorr
            SQL = SQL + " UfirAtualCorr = " + MSqlNum((VrAnteriorCorr + VrCorrecaoBens) / VrUfirBaseBens) + ", " + Chr(13)      'UfirAtualCorr
            
            SQL = SQL + " VrAtualDepr = " + MSqlNum(VrAnteriorDepr + VrMesDepr) + ", " + Chr(13)                                'VrAtualDepr
            SQL = SQL + " UfirAtualDepr = " + MSqlNum((VrAnteriorDepr + VrMesDepr) / VrUfirBaseDeprBens) + ", " + Chr(13)       'UfirAtualDepr
            
            SQL = SQL + " VrAtualCDepr = " + MSqlNum(VrAnteriorCDepr + VrMesCDepr) + ", " + Chr(13)                             'VrAtualDepr
            SQL = SQL + " UfirAtualCDepr = " + MSqlNum((VrAnteriorCDepr + VrMesCDepr) / VrUfirBaseDeprBens) + "  " + Chr(13)    'UfirAtualDepr
            
            SQL = SQL + " WHERE Empresa  =  " + MSqlStr(EmpresaBasica) + Chr(13)
            SQL = SQL + " AND   MesAno = " + MSqlStr(MesAtual)
            SQL = SQL + " AND   Registro =  " + MSqlStr(Registro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            'AJUSTANDO
            '********************************************************************************************************************
            SQL = "UPDATE CafBens SET " + Chr(13)
            SQL = SQL + " UfirDepreciacao = " + MSqlNum(QtUfirDepreciacaoBens) + "," + Chr(13)
            SQL = SQL + " UfirAtual = " + MSqlNum(QtUfirBaseBens) + ", " + Chr(13)
            SQL = SQL + " VrUfirBaseDepr = " + MSqlNum(VrUfirBaseDeprBens) + ", " + Chr(13)
            SQL = SQL + " VrCorrecao = " + MSqlStr(MStr(MVal(VrCorrecaoBens))) + ", " + Chr(13)                                 'VrCorrecao
            SQL = SQL + " VrDepreciacao = " + MSqlStr(MStr(MVal(VrDepreciacaoBens))) + ", " + Chr(13)                           'VrDepreciacao
            SQL = SQL + " VrCorrecaoDepr = " + MSqlStr(MStr(MVal(VrCorrecaoDeprBens))) + ", " + Chr(13)                         'VrMesCDepr
            SQL = SQL + " VrAtual = " + MSqlStr(MStr(MVal(VrAtualBens))) + ", " + Chr(13)                                'VrAtual
            SQL = SQL + " DataCalculo = " + MSqlDat(MDataUlt(Format(TblWorkEmp("Data"), "MMYY"))) + " " + Chr(13)               'DataCalculo
            SQL = SQL + " WHERE Empresa  =  " + AspTip + EmpresaBasica + AspTip + Chr(13)
            SQL = SQL + " AND Registro =  " + MSqlStr(Registro)
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
        Wend
    End If
    Termometro.Value = Termometro.Max
    Me.Caption = Titulo
    Set TblCons = Nothing
    Arquivo.CommitTrans
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Unload Me
End Sub
Private Sub CmdAjustar_Click()
    '****************************************************************************************************************************
    Me.Hide
    Msg = MsgBox("Deseja Ajustar os Saldos Cumulativos do Razão ???", vbQuestion + vbYesNo, "Atenção!")
    Me.Show: DoEvents
    '****************************************************************************************************************************
    If Msg = vbYes Then
        '****************************************************************************************************************************
        CmdOk.Enabled = False
        CmdAjustar.Enabled = False
        CmdSaldo.Enabled = False
        CmdCancel.Enabled = False
        '****************************************************************************************************************************
        For EE = 0 To ListaEmpresa.ListCount - 1
             ListaEmpresa.ListIndex = EE
             '****************************************************************************************************************************
             EmpresaBasica = Left(ListaEmpresa.List(EE), 2)
             '****************************************************************************************************************************
             SQL = "SELECT Registro,Empresa,DataBase,Classe,DataBaixa,VrCorrecao,VrUfirBase FROM CafBens " + Chr(13)
             SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica) + Chr(13)
            'SQL = SQL + " AND Registro = '0100482-01'" + Chr(13)   ' PARA TESTE
             SQL = SQL + " ORDER BY Empresa,Registro "
             '****************************************************************************************************************************
             Termometro.Visible = True
             Termometro.Min = 0
             Termometro.Max = PSqlCount(SQL)
             Termometro.Value = 0
             '****************************************************************************************************************************
             Set TblCons = AbreTabela.SqlSELECT(SQL)
             If Not (TblCons.EOF) Then
                 TblCons.MoveFirst
                 While Not (TblCons.EOF)
                     '********************************************************************************************************************
                     Arquivo.BeginTrans
                     '********************************************************************************************************************
                     Registro = TblCons("Registro")
                     Empresa = TblCons("Empresa")
                     DataBase = TblCons("DataBase")
                     If Not IsNull(TblCons("DataBaixa")) Then
                         MesAnoFim = MDataAtu(TblCons("DataBaixa"))
                     Else
                         MesAnoFim = MDataAtu(UltimoMes)
                     End If
                     MesAno = MDataAtu(DataBase)
                     Classe = TblCons("Classe")
                     '********************************************************************************************************************
                     If Termometro.Value < Termometro.Max Then Termometro.Value = Termometro.Value + 1
                     '********************************************************************************************************************
                     Me.Caption = " AJUSTANDO REGISTRO : " + TblCons("Registro") + "  EMPRESA : " + Empresa
                     DoEvents
                     '********************************************************************************************************************
                     SQL = " UPDATE CafBensCalc SET " + Chr(13)
                     SQL = SQL + " VrMesAquisicao = " + MSqlNum(TblCons("VrCorrecao")) + "," + Chr(13)
                     SQL = SQL + " UfirMesAquisicao = " + MSqlNum(TblCons("VrUfirBase")) + Chr(13)
                     SQL = SQL + " WHERE Registro = " + MSqlStr(TblCons("Registro")) + Chr(13)
                     SQL = SQL + " AND   Empresa = " + MSqlStr(TblCons("Empresa")) + Chr(13)
                     SQL = SQL + " AND   MesAno = " + MSqlStr(Format("01/" + Left(MesAno, 2) + "/" + Right(MesAno, 2), "MM/YYYY"))
                     AbreTabela.SqlSELECT (SQL)
                     '********************************************************************************************************************
                     If CDate(MDataUlt(MesAno)) <= CDate(MDataUlt(MDataPrx(MesAnoFim))) Then
                        While Not (CDate(MDataUlt(MesAno)) <= CDate(MDataUlt(MDataPrx(MesAnoFim))))
                            '*************************************************************************************************************
                            MesAnoBase = Format("01/" + Left(MesAno, 2) + "/" + Right(MesAno, 2), "MM/YYYY")
                            '*************************************************************************************************************
                            SQL = " SELECT Registro" + Chr(13)
                            SQL = SQL + " FROM CafBensCalc" + Chr(13)
                            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
                            SQL = SQL + " AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                            SQL = SQL + " AND   MesAno = " + MSqlStr(MesAnoBase)
                            Set TblConsCalc = AbreTabela.SqlSELECT(SQL)
                            If TblConsCalc.EOF Then
                                SQL = " INSERT INTO CafBensCalc (" + Chr(13)
                                SQL = SQL + " Registro," + Chr(13)
                                SQL = SQL + " Data," + Chr(13)
                                SQL = SQL + " Classe," + Chr(13)
                                SQL = SQL + " Empresa," + Chr(13)
                                SQL = SQL + " MesAno," + Chr(13)
                                SQL = SQL + " VrAnteriorBase," + Chr(13)
                                SQL = SQL + " UfirAnteriorBase," + Chr(13)
                                SQL = SQL + " VrAnteriorCorr," + Chr(13)
                                SQL = SQL + " UfirAnteriorCorr," + Chr(13)
                                SQL = SQL + " VrAnteriorDepr," + Chr(13)
                                SQL = SQL + " UfirAnteriorDepr," + Chr(13)
                                SQL = SQL + " VrAnteriorCDepr," + Chr(13)
                                SQL = SQL + " UfirAnteriorCDepr," + Chr(13)
                                SQL = SQL + " VrMesAquisicao," + Chr(13)
                                SQL = SQL + " UfirMesAquisicao," + Chr(13)
                                SQL = SQL + " VrMesBaixa," + Chr(13)
                                SQL = SQL + " UfirMesBaixa," + Chr(13)
                                SQL = SQL + " VrMesBaixaDepr," + Chr(13)
                                SQL = SQL + " UfirMesBaixaDepr," + Chr(13)
                                SQL = SQL + " VrMesCorr," + Chr(13)
                                SQL = SQL + " UfirMesCorr," + Chr(13)
                                SQL = SQL + " VrMesDepr," + Chr(13)
                                SQL = SQL + " UfirMesDepr," + Chr(13)
                                SQL = SQL + " VrMesCDepr," + Chr(13)
                                SQL = SQL + " UfirMesCDepr," + Chr(13)
                                SQL = SQL + " VrAtualBase," + Chr(13)
                                SQL = SQL + " UfirAtualBase," + Chr(13)
                                SQL = SQL + " VrAtualCorr," + Chr(13)
                                SQL = SQL + " UfirAtualCorr," + Chr(13)
                                SQL = SQL + " VrAtualDepr," + Chr(13)
                                SQL = SQL + " UfirAtualDepr," + Chr(13)
                                SQL = SQL + " VrAtualCDepr," + Chr(13)
                                SQL = SQL + " UfirAtualCDepr)" + Chr(13)
                                SQL = SQL + " VALUES (" + Chr(13)
                                SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
                                SQL = SQL + MSqlDat(DataBase) + "," + Chr(13)
                                SQL = SQL + MSqlStr(Classe) + "," + Chr(13)
                                SQL = SQL + MSqlStr(Empresa) + "," + Chr(13)
                                SQL = SQL + MSqlStr(MesAnoBase) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                SQL = SQL + MSqlNum(0) + ")"
                                AbreTabela.SqlSELECT (SQL)
                            End If
                            '*************************************************************************************************************
                            MesAno = MDataPrx(MesAno)
                        Wend
                        '********************************************************************************************************************
                        SQL = " SELECT ROWID," + Chr(13)
                        SQL = SQL + " VrMesAquisicao," + Chr(13)
                        SQL = SQL + " VrMesBaixa," + Chr(13)
                        SQL = SQL + " UfirMesAquisicao," + Chr(13)
                        SQL = SQL + " UfirMesBaixa," + Chr(13)
                        SQL = SQL + " UfirAtualCorr" + Chr(13)
                        SQL = SQL + " FROM  CafBensCalc" + Chr(13)
                        SQL = SQL + " WHERE Registro = " + MSqlStr(TblCons("Registro")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(TblCons("Empresa")) + Chr(13)
                        SQL = SQL + " ORDER BY SUBSTR(MesAno,4,4), SUBSTR(MesAno,1,2)"
                        Set TblConsAc = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsAc.EOF) Then
                            TblConsAc.MoveFirst
                            '********************************************************************************************************************
                            VrSaldoCorr = 0
                            UfirSaldoCorr = 0
                            '********************************************************************************************************************
                            While Not (TblConsAc.EOF)
                                SQL = " UPDATE CafBensCalc SET " + Chr(13)
                                '********************************************************************************************************************
                                SQL = SQL + " VrAnteriorCorr = " + MSqlNum(VrSaldoCorr) + "," + Chr(13)
                                SQL = SQL + " UfirAnteriorCorr = " + MSqlNum(UfirSaldoCorr) + "," + Chr(13)
                                '********************************************************************************************************************
                                VrSaldoCorr = VrSaldoCorr + TblConsAc("VrMesAquisicao")
                                VrSaldoCorr = VrSaldoCorr - TblConsAc("VrMesBaixa")
                                '********************************************************************************************************************
                                UfirSaldoCorr = UfirSaldoCorr + TblConsAc("UfirMesAquisicao")
                                UfirSaldoCorr = UfirSaldoCorr - TblConsAc("UfirMesBaixa")
                                '********************************************************************************************************************
                                SQL = SQL + " VrAtualCorr = " + MSqlNum(VrSaldoCorr) + "," + Chr(13)
                                SQL = SQL + " UfirAtualCorr = " + MSqlNum(UfirSaldoCorr) + Chr(13)
                                '********************************************************************************************************************
                                SQL = SQL + " WHERE ROWID = " + MSqlStr(TblConsAc("ROWID"))
                                AbreTabela.SqlSELECT (SQL)
                                '********************************************************************************************************************
                                TblConsAc.MoveNext
                            Wend
                        End If
                     End If
                     Set TblConsAc = Nothing
                     '********************************************************************************************************************
                     Arquivo.CommitTrans
                     '********************************************************************************************************************
                     TblCons.MoveNext
                 Wend
             End If
        Next EE
        Unload Me
    End If
End Sub
Private Sub CmdSaldo_Click()
   '****************************************************************************************************************************
    CmdAjustar.Enabled = False
    CmdSaldo.Enabled = False
    CmdOk.Enabled = False
    CmdCancel.Enabled = False
    '****************************************************************************************************************************
    Me.Hide
    Msg = MsgBox(UCase("NÃO PROCEDA ESTA MANUTENÇÃO SEM AUTORIZAÇÃO DA LINNER" + Chr(13) + Chr(13) + "    Deseja ajustar os Saldos Iniciais do Sistema ???"), vbExclamation + vbYesNo, "ATENÇÃO ! ! !")
    Me.Show: DoEvents
    If Msg = vbYes Then
        Me.Hide
        Senha = UCase(InputBox("INFORME A SENHA PARA A CARGA DO SALDO", "ATENÇÃO ! ! !", "", MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
        If Senha <> UCase("CARGA") Then
           MsgBox "SENHA INVÁLIDA", vbExclamation, "Atenção ! ! !"
           Me.Show: DoEvents
           Exit Sub
        End If
        Me.Show: DoEvents
        CarregarSaldoInicial
    End If
    Unload Me
End Sub
Private Sub TxtDataBase_GotFocus()
    TxtDataBase.SelStart = 0
    TxtDataBase.SelLength = Len(TxtDataBase)
    TxtDataBase.BackColor = &H80000016
End Sub
Private Sub TxtDataBase_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataBase_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataBase_LostFocus()
    TxtDataBase.BackColor = &H80000005
    If Len(TxtDataBase) <> 0 Then
        Set Foco = Me.TxtDataBase
        MascTip = "##/####": MascCpo = TxtDataBase: Mascara: TxtDataBase = MascRet
    End If
End Sub
Private Sub CarregarSaldoInicial()
    Screen.MousePointer = vbHourglass
    DataBase = MDataUlt(TxtDataBase)
    '****************************************************************************************************************************
    SQL = " SELECT Registro," + Chr(13)
    SQL = SQL + " Classe," + Chr(13)
    SQL = SQL + " VrBase," + Chr(13)
    SQL = SQL + " VrCorrecao," + Chr(13)
    SQL = SQL + " VrDepreciacao," + Chr(13)
    SQL = SQL + " VrCorrecaoDepr," + Chr(13)
    SQL = SQL + " VrAtual," + Chr(13)
    SQL = SQL + " UfirAtual," + Chr(13)
    SQL = SQL + " VrUfirBase," + Chr(13)
    SQL = SQL + " VrUfirBaseDepr" + Chr(13)
    SQL = SQL + " FROM  CafBens" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   TO_CHAR(DataBase,'MM/RRRR') = " + MSqlStr(TxtDataBase) + Chr(13)
    SQL = SQL + " ORDER BY Registro"
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL) + 1
    Termometro.Value = 0
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            SQL = " DELETE CafBensCalc" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblCons("Registro")) + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   MesAno = " + MSqlStr(TxtDataBase)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " INSERT INTO CafBensCalc (" + Chr(13)
            SQL = SQL + " Registro," + Chr(13)
            SQL = SQL + " Data," + Chr(13)
            SQL = SQL + " Classe," + Chr(13)
            SQL = SQL + " Empresa," + Chr(13)
            SQL = SQL + " MesAno," + Chr(13)
            SQL = SQL + " VrAnteriorBase," + Chr(13)
            SQL = SQL + " UfirAnteriorBase," + Chr(13)
            SQL = SQL + " VrAnteriorCorr," + Chr(13)
            SQL = SQL + " UfirAnteriorCorr," + Chr(13)
            SQL = SQL + " VrAnteriorDepr," + Chr(13)
            SQL = SQL + " UfirAnteriorDepr," + Chr(13)
            SQL = SQL + " VrAnteriorCDepr," + Chr(13)
            SQL = SQL + " UfirAnteriorCDepr," + Chr(13)
            SQL = SQL + " VrMesAquisicao," + Chr(13)
            SQL = SQL + " UfirMesAquisicao," + Chr(13)
            SQL = SQL + " VrMesBaixa," + Chr(13)
            SQL = SQL + " UfirMesBaixa," + Chr(13)
            SQL = SQL + " VrMesBaixaDepr," + Chr(13)
            SQL = SQL + " UfirMesBaixaDepr," + Chr(13)
            SQL = SQL + " VrMesCorr," + Chr(13)
            SQL = SQL + " UfirMesCorr," + Chr(13)
            SQL = SQL + " VrMesDepr," + Chr(13)
            SQL = SQL + " UfirMesDepr," + Chr(13)
            SQL = SQL + " VrMesCDepr," + Chr(13)
            SQL = SQL + " UfirMesCDepr," + Chr(13)
            SQL = SQL + " VrAtualBase," + Chr(13)
            SQL = SQL + " UfirAtualBase," + Chr(13)
            SQL = SQL + " VrAtualCorr," + Chr(13)
            SQL = SQL + " UfirAtualCorr," + Chr(13)
            SQL = SQL + " VrAtualDepr," + Chr(13)
            SQL = SQL + " UfirAtualDepr," + Chr(13)
            SQL = SQL + " VrAtualCDepr," + Chr(13)
            SQL = SQL + " UfirAtualCDepr)" + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(TblCons("Registro")) + "," + Chr(13)          'Registro
            SQL = SQL + MSqlDat(DataBase) + "," + Chr(13)                     'Data
            SQL = SQL + MSqlStr(TblCons("Classe")) + "," + Chr(13)            'Classe
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)        'Empresa
            SQL = SQL + MSqlStr(TxtDataBase) + "," + Chr(13)                  'MesAno
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                            'VrAnteriorBase
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                            'UfirAnteriorBase
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                            'VrAnteriorCorr
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                            'UfirAnteriorCorr
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                            'VrAnteriorDepr
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                            'UfirAnteriorDepr
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                            'VrAnteriorCDepr
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                            'UfirAnteriorCDepr
            '************************************************************************************************
            SQL = SQL + MSqlNum(TblCons("VrBase")) + "," + Chr(13)                                                'VrMesAquisicao
            SQL = SQL + MSqlNum(TblCons("VrBase") / TblCons("VrUfirBase")) + "," + Chr(13)                        'UfirMesAquisicao
            '************************************************************************************************
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                            'VrMesBaixa
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                            'UfirMesBaixa
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                            'VrMesBaixaDepr
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                            'UfirMesBaixaDepr
            '************************************************************************************************
            SQL = SQL + MSqlNum(TblCons("VrCorrecao")) + "," + Chr(13)                                            'VrMesCorr
            SQL = SQL + MSqlNum(TblCons("VrCorrecao") / TblCons("VrUfirBase")) + "," + Chr(13)                    'UfirMesCorr
            '************************************************************************************************
            SQL = SQL + MSqlNum(TblCons("VrDepreciacao")) + "," + Chr(13)                                         'VrMesDepr
            SQL = SQL + MSqlNum(TblCons("VrDepreciacao") / TblCons("VrUfirBaseDepr")) + "," + Chr(13)             'UfirMesDepr
            '************************************************************************************************
            SQL = SQL + MSqlNum(TblCons("VrCorrecaoDepr")) + "," + Chr(13)                                        'VrMesCDepr
            SQL = SQL + MSqlNum(TblCons("VrCorrecaoDepr") / TblCons("VrUfirBaseDepr")) + "," + Chr(13)            'UfirMesCDepr
            '************************************************************************************************
            SQL = SQL + MSqlNum(TblCons("VrAtual")) + "," + Chr(13)                                               'VrAtualBase
            SQL = SQL + MSqlNum(TblCons("UfirAtual")) + "," + Chr(13)                                             'UfirAtualBase
            '************************************************************************************************
            SQL = SQL + MSqlNum(TblCons("VrCorrecao")) + "," + Chr(13)                                            'VrAtualCorr
            SQL = SQL + MSqlNum(TblCons("VrCorrecao") / TblCons("VrUfirBase")) + "," + Chr(13)                    'UfirAtualCorr
            '************************************************************************************************
            SQL = SQL + MSqlNum(TblCons("VrDepreciacao")) + "," + Chr(13)                                         'VrAtualDepr
            SQL = SQL + MSqlNum(TblCons("VrDepreciacao") / TblCons("VrUfirBaseDepr")) + "," + Chr(13)             'UfirAtualDepr
            '************************************************************************************************
            SQL = SQL + MSqlNum(TblCons("VrCorrecaoDepr")) + "," + Chr(13)                                        'VrAtualCDepr
            SQL = SQL + MSqlNum(TblCons("VrCorrecaoDepr") / TblCons("VrUfirBaseDepr")) + ")"                      'UfirAtualCDepr
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
    Termometro.Visible = False
    Screen.MousePointer = 0
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
End Sub
