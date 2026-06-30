VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivPis 
   Caption         =   "Projeção de Cálculo para PIS e COFINS"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11475
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmLivPis.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FraOk 
      Height          =   6345
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   11355
      Begin VBUProgressBarControl.VBUProgress XTermometro 
         Height          =   255
         Left            =   120
         Top             =   2550
         Visible         =   0   'False
         Width           =   4380
         _ExtentX        =   7726
         _ExtentY        =   450
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   65280
         Picture         =   "FrmLivPis.frx":08CA
         FillStyle       =   1
         Value           =   50
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&Visualisar"
         Height          =   1300
         Left            =   1200
         Picture         =   "FrmLivPis.frx":08E6
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   5000
         Width           =   1100
      End
      Begin VB.CommandButton CmdDetalhar 
         Caption         =   "&Detalhar"
         Height          =   1300
         Left            =   2310
         Picture         =   "FrmLivPis.frx":0BF0
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   5000
         Width           =   1100
      End
      Begin VB.CommandButton CmdSair 
         Caption         =   "&Sair"
         Height          =   1300
         Left            =   3420
         Picture         =   "FrmLivPis.frx":0EFA
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   5000
         Width           =   1100
      End
      Begin VB.CommandButton CmdFiltrar 
         Caption         =   "&OK"
         Height          =   1300
         Left            =   90
         Picture         =   "FrmLivPis.frx":1204
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   5000
         Width           =   1100
      End
      Begin VB.CheckBox ChkTodos 
         Caption         =   "Check1"
         Height          =   210
         Left            =   150
         TabIndex        =   2
         ToolTipText     =   "Marcar e Desmarcar Todos"
         Top             =   270
         Width           =   160
      End
      Begin VB.Frame Frame3 
         Height          =   465
         Left            =   120
         TabIndex        =   15
         Top             =   4470
         Width           =   4400
         Begin VB.OptionButton OptAnal 
            Caption         =   "Analítico por Data"
            Height          =   210
            Index           =   0
            Left            =   2070
            TabIndex        =   16
            Top             =   170
            Width           =   1700
         End
         Begin VB.OptionButton OptAnal 
            Caption         =   "Sintético"
            Height          =   210
            Index           =   1
            Left            =   570
            TabIndex        =   17
            Top             =   170
            Value           =   -1  'True
            Width           =   1215
         End
      End
      Begin VB.ListBox Lista 
         BackColor       =   &H00FEF2FF&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5670
         Left            =   4740
         TabIndex        =   22
         Top             =   500
         Width           =   6525
      End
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
         Height          =   1980
         Left            =   120
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   3
         Top             =   480
         Width           =   4400
      End
      Begin VB.Frame Frame2 
         Height          =   645
         Left            =   120
         TabIndex        =   4
         Top             =   2790
         Width           =   4400
         Begin VB.CheckBox ChkTipo 
            Caption         =   "Despesas"
            Height          =   225
            Index           =   5
            Left            =   120
            TabIndex        =   23
            Top             =   360
            Value           =   1  'Checked
            Width           =   1095
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "Compras"
            Height          =   225
            Index           =   0
            Left            =   120
            TabIndex        =   5
            Top             =   150
            Value           =   1  'Checked
            Width           =   1035
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "Dev.Clientes"
            Height          =   225
            Index           =   1
            Left            =   3120
            TabIndex        =   6
            Top             =   120
            Value           =   1  'Checked
            Width           =   1245
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "Faturamento "
            Height          =   225
            Index           =   2
            Left            =   1290
            TabIndex        =   7
            Top             =   150
            Value           =   1  'Checked
            Width           =   1305
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "Dev.a Fornecedores"
            Height          =   225
            Index           =   3
            Left            =   1290
            TabIndex        =   8
            Top             =   360
            Value           =   1  'Checked
            Width           =   1785
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "Ecf"
            Height          =   225
            Index           =   4
            Left            =   3120
            TabIndex        =   9
            Top             =   360
            Value           =   1  'Checked
            Width           =   615
         End
      End
      Begin Threed.SSFrame FraData 
         Height          =   600
         Left            =   120
         TabIndex        =   10
         Top             =   3400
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
         Begin VB.TextBox TxtDatMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   14
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtDatMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   12
            Top             =   200
            Width           =   1400
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2700
            TabIndex        =   13
            Top             =   200
            Width           =   105
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Período  :"
            Height          =   195
            Left            =   240
            TabIndex        =   11
            Top             =   210
            Width           =   705
         End
      End
      Begin VB.Label LblLista 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "MOVIMENTOS"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   4740
         TabIndex        =   24
         Top             =   250
         Width           =   6525
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "EMPRESAS"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   120
         TabIndex        =   1
         Top             =   270
         Width           =   4400
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   5715
         Left            =   4770
         Picture         =   "FrmLivPis.frx":21AE
         Stretch         =   -1  'True
         Top             =   300
         Width           =   6435
      End
   End
End
Attribute VB_Name = "FrmLivPis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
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
    Me.Show
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    LblLista.Visible = False
    Lista.Visible = False
    Lista.Clear
    '****************************************************************************************************************************
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
   MDIForm1.StatusBar1.Panels(1) = Me.Caption
   MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub ChkTodos_Click()
    If ChkTodos.Value = 0 Then
        For A = 0 To ListaEmpresa.ListCount - 1
            ListaEmpresa.Selected(A) = False
        Next A
    Else
        For A = 0 To ListaEmpresa.ListCount - 1
            ListaEmpresa.Selected(A) = True
        Next A
    End If
    ListaEmpresa.TopIndex = 0
    ListaEmpresa.ListIndex = -1
    LblLista.Visible = False
    Lista.Visible = False
    Lista.Clear
End Sub
Private Sub ChkTipo_Click(Index As Integer)
    LblLista.Visible = False
    Lista.Visible = False
    Lista.Clear
End Sub
Private Sub ListaEmpresa_Click()
    LblLista.Visible = False
    Lista.Visible = False
    Lista.Clear
End Sub
Private Sub OptAnal_Click(Index As Integer)
    LblLista.Visible = False
    Lista.Visible = False
    Lista.Clear
End Sub
Private Sub OptIcms_Click(Index As Integer)
    LblLista.Visible = False
    Lista.Visible = False
    Lista.Clear
End Sub
Private Sub TxtDatMin_GotFocus()
    TxtDatMin.SelStart = 0
    TxtDatMin.SelLength = Len(TxtDatMin)
    LblLista.Visible = False
    Lista.Visible = False
    Lista.Clear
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
    LblLista.Visible = False
    Lista.Visible = False
    Lista.Clear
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
    If PLstCount(ListaEmpresa) = 0 Then
        MsgBox UCase("Selecione pelo menos uma Empresa"), vbCritical, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtDatMin = "" Or TxtDatMax = "" Then
        MsgBox "Verifique datas sem preenchimento ...", vbExclamation, "Atenção   !!!"
        TxtDatMin.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblLista.Visible = False
    Lista.Visible = False
    Lista.Clear
    '****************************************************************************************************************************
    TotalBaseApur = 0
    TotalPisApur = 0
    TotalCofinsApur = 0
    TotalIsentoApur = 0
    TotalOutrasApur = 0
    TotalSTApur = 0
    TotalValorContabilApur = 0
    TotalIpiApur = 0
    TotalIcmsStApur = 0
    TotalVrIcmsApur = 0
    '****************************************************************************************************************************
    XTermometro.Min = 0
    XTermometro.Value = 0
    XTermometro.Max = 100
    XTermometro.Visible = True
    '****************************************************************************************************************************
    Lista.Clear
    '****************************************************************************************************************************
    Ms = String(95, "*"): Lista.AddItem (Ms)
    Ms = "RESUMO DE PIS/COFINS       " + TxtDatMin + " A " + TxtDatMax
    Ms = Ms + Space(26) + Format(Date, "DD/MM/YYYY") + " " + CStr(Time)
    Lista.AddItem (Ms)
    Ms = String(95, "*"): Lista.AddItem (Ms)
    For A = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.Selected(A) = True Then
            Ms = ListaEmpresa.List(A): Lista.AddItem (Ms)
        End If
    Next A
    Ms = String(95, "*"): Lista.AddItem (Ms)
    '****************************************************************************************************************************
    If OptAnal(0).Value = True Then
        '************************************************************************************************************************
        TotalBase = 0
        TotalPis = 0
        TotalCofins = 0
        TotalValorContabil = 0
        '************************************************************************************************************************
        Ms = String(95, " "): Lista.AddItem (Ms)
        Ms = Left("-------- >>>>>> C O M P R A S <<<<<< " + String(95, "-"), 95): Lista.AddItem (Ms)
        Ms = String(95, " "): Lista.AddItem (Ms)
        Ms = "   DATA            BASE TRIB.           PIS         COFINS          TOTAL  VALORCONTABIL": Lista.AddItem (Ms)
        Ms = String(95, "-"): Lista.AddItem (Ms)
        '************************************************************************************************************************
        If ChkTipo(0).Value = 1 Then
            '********************************************************************************************************************
            SQL = " SELECT "
            SQL = SQL + " P.Registro AS Registro," + Chr(13)
            SQL = SQL + " P.Data AS Data," + Chr(13)
            SQL = SQL + " SUM(I.PisBase) AS VrBase," + Chr(13)
            SQL = SQL + " SUM(I.PisImposto) AS VrPis," + Chr(13)
            SQL = SQL + " SUM(I.CofinsImposto) AS VrCofins," + Chr(13)
            SQL = SQL + " SUM(I.ValorContabil) AS VrContabil" + Chr(13)
            SQL = SQL + " FROM LivPisCofins P," + Chr(13)
            SQL = SQL + " LivPisCofinsGems I" + Chr(13)
            SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND EXISTS ( Select 1 FROM EstGems G " + Chr(13)
            SQL = SQL + " INNER JOIN CadTipoMovimento C" + Chr(13)
            SQL = SQL + " ON ( G.TipoMovimento = C.Codigo " + Chr(13)
            SQL = SQL + " AND C.EnergiaEletrica Is Null" + Chr(13)
            SQL = SQL + " AND C.Transporte Is Null" + Chr(13)
            SQL = SQL + " AND C.TeleComunicacao Is Null)" + Chr(13)
            SQL = SQL + " WHERE G.Registro=I.GEMS" + Chr(13)
            SQL = SQL + " AND G.TipoGems=" + MSqlStr("1") + Chr(13)
            SQL = SQL + " AND G.DocumentoEspecie <>" + MSqlStr("CT") + ")" + Chr(13)
            SQL = SQL + " AND   P.Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
            SQL = SQL + " GROUP BY P.Data,P.Registro" + Chr(13)
            SQL = SQL + " ORDER BY P.Data,P.Registro" + Chr(13)
            '************************************************************************************************************************
            XTermometro.Visible = True
            XTermometro.Min = 0
            XTermometro.Value = 0
            XTermometro.Max = PSqlCount(SQL)
            XTermometro.Visible = True
            '************************************************************************************************************************
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    '****************************************************************************************************************
                    XTermometro.Value = XTermometro.Value + 1: DoEvents
                    '****************************************************************************************************************
                    Base = MVal(TblCons("VrBase"))
                    Pis = MVal(TblCons("VrPis"))
                    Cofins = MVal(TblCons("VrCofins"))
                    ValorContabil = MVal(TblCons("VrContabil"))
                    '****************************************************************************************************************
                    TotalBase = TotalBase + Base
                    TotalPis = TotalPis + Pis
                    TotalCofins = TotalCofins + Cofins
                    TotalValorContabil = TotalValorContabil + ValorContabil
                    TotalIpi = TotalIpi + Ipi
                    '****************************************************************************************************************
                    Ms = Format(TblCons("Data"), "DD/MM/YYYY") + " "
                    Ms = Ms + PFormat(Abs(Base), "9.999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(Pis), "999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(Cofins), "999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(Pis + Cofins), "999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(ValorContabil), "999.999.99#,##") + "C"
                    Lista.AddItem (Ms)
                    '****************************************************************************************************************
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '************************************************************************************************************************
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = "SUB-TOTAL    "
            Ms = Ms + PFormat(Abs(TotalBase), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis + TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalValorContabil), "999.999.99#,##") + "C"
            Lista.AddItem (Ms)
            '************************************************************************************************************************
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '************************************************************************************************************************
            TotalBaseApur = TotalBaseApur + TotalBase
            TotalPisApur = TotalPisApur + TotalPis
            TotalCofinsApur = TotalCofinsApur + TotalCofins
            TotalValorContabilApur = TotalValorContabilApur + TotalValorContabil
        End If
        '************************************************************************************************************************
        If ChkTipo(5).Value = 1 Then
            '************************************************************************************************************************
            TotalBase = 0
            TotalPis = 0
            TotalCofins = 0
            TotalValorContabil = 0
            '************************************************************************************************************************
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = Left("-------- >>>>>> D E S P E S A S <<<<<< " + String(95, "-"), 95): Lista.AddItem (Ms)
            Ms = String(95, " "): Lista.AddItem (Ms)
'            Ms = "   DATA            BASE TRIB.           PIS         COFINS          TOTAL  VALORCONTABIL": Lista.AddItem (Ms)
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '************************************************************************************************************************
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = Left("-------- >>>>>> E N E R G I A  E L É T R I C A <<<<<< " + String(95, "-"), 95): Lista.AddItem (Ms)
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = "   DATA            BASE TRIB.           PIS         COFINS          TOTAL  VALORCONTABIL": Lista.AddItem (Ms)
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '************************************************************************************************************************
            
            SQL = " SELECT "
            SQL = SQL + " P.Registro AS Registro," + Chr(13)
            SQL = SQL + " P.Data AS Data," + Chr(13)
            SQL = SQL + " SUM(I.PisBase) AS VrBase," + Chr(13)
            SQL = SQL + " SUM(I.PisImposto) AS VrPis," + Chr(13)
            SQL = SQL + " SUM(I.CofinsImposto) AS VrCofins," + Chr(13)
            SQL = SQL + " SUM(I.ValorContabil) AS VrContabil" + Chr(13)
            SQL = SQL + " FROM LivPisCofins P," + Chr(13)
            SQL = SQL + " LivPisCofinsGems I" + Chr(13)
            SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND EXISTS ( Select 1 FROM EstGems G " + Chr(13)
            SQL = SQL + " INNER JOIN CadTipoMovimento C" + Chr(13)
            SQL = SQL + " ON ( G.TipoMovimento = C.Codigo " + Chr(13)
            SQL = SQL + " AND C.EnergiaEletrica=" + MSqlStr("X") + Chr(13)
            SQL = SQL + " AND C.Transporte Is Null" + Chr(13)
            SQL = SQL + " AND C.TeleComunicacao Is Null)" + Chr(13)
            SQL = SQL + " WHERE G.Registro=I.GEMS" + Chr(13)
            SQL = SQL + " AND G.TipoGems=" + MSqlStr("1") + Chr(13)
            SQL = SQL + " AND G.DocumentoEspecie <>" + MSqlStr("CT") + ")" + Chr(13)
            SQL = SQL + " AND   P.Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
            SQL = SQL + " GROUP BY P.Data,P.Registro" + Chr(13)
            SQL = SQL + " ORDER BY P.Data,P.Registro" + Chr(13)
            '************************************************************************************************************************
            XTermometro.Visible = True
            XTermometro.Min = 0
            XTermometro.Value = 0
            XTermometro.Max = PSqlCount(SQL)
            XTermometro.Visible = True
            '************************************************************************************************************************
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    '****************************************************************************************************************
                    XTermometro.Value = XTermometro.Value + 1: DoEvents
                    '****************************************************************************************************************
                    Base = MVal(TblCons("VrBase"))
                    Pis = MVal(TblCons("VrPis"))
                    Cofins = MVal(TblCons("VrCofins"))
                    ValorContabil = MVal(TblCons("VrContabil"))
                    '****************************************************************************************************************
                    TotalBase = TotalBase + Base
                    TotalPis = TotalPis + Pis
                    TotalCofins = TotalCofins + Cofins
                    TotalValorContabil = TotalValorContabil + ValorContabil
                    TotalIpi = TotalIpi + Ipi
                    '****************************************************************************************************************
                    Ms = Format(TblCons("Data"), "DD/MM/YYYY") + " "
                    Ms = Ms + PFormat(Abs(Base), "9.999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(Pis), "999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(Cofins), "999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(Pis + Cofins), "999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(ValorContabil), "999.999.99#,##") + "C"
                    Lista.AddItem (Ms)
                    '****************************************************************************************************************
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '************************************************************************************************************************
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = "SUB-TOTAL    "
            Ms = Ms + PFormat(Abs(TotalBase), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis + TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalValorContabil), "999.999.99#,##") + "C"
            Lista.AddItem (Ms)
            '************************************************************************************************************************
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '************************************************************************************************************************
            TotalBaseApur = TotalBaseApur + TotalBase
            TotalPisApur = TotalPisApur + TotalPis
            TotalCofinsApur = TotalCofinsApur + TotalCofins
            TotalValorContabilApur = TotalValorContabilApur + TotalValorContabil
            
            '************************************************************************************************************************
            TotalBase = 0
            TotalPis = 0
            TotalCofins = 0
            TotalValorContabil = 0
            '************************************************************************************************************************
            '*******************************DESPESAS TRANSPORTE**********************************************************************
            '************************************************************************************************************************
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = Left("-------- >>>>>> T R A N S P O R T E <<<<<< " + String(95, "-"), 95): Lista.AddItem (Ms)
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = "   DATA            BASE TRIB.           PIS         COFINS          TOTAL  VALORCONTABIL": Lista.AddItem (Ms)
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '************************************************************************************************************************
            SQL = " SELECT "
            SQL = SQL + " P.Registro AS Registro," + Chr(13)
            SQL = SQL + " P.Data AS Data," + Chr(13)
            SQL = SQL + " SUM(I.PisBase) AS VrBase," + Chr(13)
            SQL = SQL + " SUM(I.PisImposto) AS VrPis," + Chr(13)
            SQL = SQL + " SUM(I.CofinsImposto) AS VrCofins," + Chr(13)
            SQL = SQL + " SUM(I.ValorContabil) AS VrContabil" + Chr(13)
            SQL = SQL + " FROM LivPisCofins P," + Chr(13)
            SQL = SQL + " LivPisCofinsGems I" + Chr(13)
            SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND EXISTS ( Select 1 FROM EstGems G " + Chr(13)
            SQL = SQL + " INNER JOIN CadTipoMovimento C" + Chr(13)
            SQL = SQL + " ON ( G.TipoMovimento = C.Codigo " + Chr(13)
            SQL = SQL + " AND C.EnergiaEletrica Is Null" + Chr(13)
            SQL = SQL + " AND C.Transporte=" + MSqlStr("X") + Chr(13)
            SQL = SQL + " AND C.TeleComunicacao Is Null)" + Chr(13)
            SQL = SQL + " WHERE G.Registro=I.GEMS" + Chr(13)
            SQL = SQL + " AND G.TipoGems=" + MSqlStr("1") + Chr(13)
            SQL = SQL + " AND G.DocumentoEspecie=" + MSqlStr("CT") + ")" + Chr(13)
            SQL = SQL + " AND   P.Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
            SQL = SQL + " GROUP BY P.Data,P.Registro" + Chr(13)
            SQL = SQL + " ORDER BY P.Data,P.Registro" + Chr(13)
            '************************************************************************************************************************
            XTermometro.Visible = True
            XTermometro.Min = 0
            XTermometro.Value = 0
            XTermometro.Max = PSqlCount(SQL)
            XTermometro.Visible = True
            '************************************************************************************************************************
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    '****************************************************************************************************************
                    XTermometro.Value = XTermometro.Value + 1: DoEvents
                    '****************************************************************************************************************
                    Base = MVal(TblCons("VrBase"))
                    Pis = MVal(TblCons("VrPis"))
                    Cofins = MVal(TblCons("VrCofins"))
                    ValorContabil = MVal(TblCons("VrContabil"))
                    '****************************************************************************************************************
                    TotalBase = TotalBase + Base
                    TotalPis = TotalPis + Pis
                    TotalCofins = TotalCofins + Cofins
                    TotalValorContabil = TotalValorContabil + ValorContabil
                    TotalIpi = TotalIpi + Ipi
                    '****************************************************************************************************************
                    Ms = Format(TblCons("Data"), "DD/MM/YYYY") + " "
                    Ms = Ms + PFormat(Abs(Base), "9.999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(Pis), "999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(Cofins), "999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(Pis + Cofins), "999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(ValorContabil), "999.999.99#,##") + "C"
                    Lista.AddItem (Ms)
                    '****************************************************************************************************************
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '************************************************************************************************************************
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = "SUB-TOTAL    "
            Ms = Ms + PFormat(Abs(TotalBase), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis + TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalValorContabil), "999.999.99#,##") + "C"
            Lista.AddItem (Ms)
            '************************************************************************************************************************
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '************************************************************************************************************************
            TotalBaseApur = TotalBaseApur + TotalBase
            TotalPisApur = TotalPisApur + TotalPis
            TotalCofinsApur = TotalCofinsApur + TotalCofins
            TotalValorContabilApur = TotalValorContabilApur + TotalValorContabil
            
            '************************************************************************************************************************
            TotalBase = 0
            TotalPis = 0
            TotalCofins = 0
            TotalValorContabil = 0
            '************************************************************************************************************************
            '*******************************DESPESAS TELECOMUNICAÇÃO*****************************************************************
            '************************************************************************************************************************
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = Left("-------- >>>>>> T E L E C O M U N I C A Ç Ã O <<<<<< " + String(95, "-"), 95): Lista.AddItem (Ms)
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = "   DATA            BASE TRIB.           PIS         COFINS          TOTAL  VALORCONTABIL": Lista.AddItem (Ms)
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '************************************************************************************************************************
            
            SQL = " SELECT "
            SQL = SQL + " P.Registro AS Registro," + Chr(13)
            SQL = SQL + " P.Data AS Data," + Chr(13)
            SQL = SQL + " SUM(I.PisBase) AS VrBase," + Chr(13)
            SQL = SQL + " SUM(I.PisImposto) AS VrPis," + Chr(13)
            SQL = SQL + " SUM(I.CofinsImposto) AS VrCofins," + Chr(13)
            SQL = SQL + " SUM(I.ValorContabil) AS VrContabil" + Chr(13)
            SQL = SQL + " FROM LivPisCofins P," + Chr(13)
            SQL = SQL + " LivPisCofinsGems I" + Chr(13)
            SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND EXISTS ( Select 1 FROM EstGems G " + Chr(13)
            SQL = SQL + " INNER JOIN CadTipoMovimento C" + Chr(13)
            SQL = SQL + " ON ( G.TipoMovimento = C.Codigo " + Chr(13)
            SQL = SQL + " AND C.EnergiaEletrica Is Null" + Chr(13)
            SQL = SQL + " AND C.Transporte Is Null" + Chr(13)
            SQL = SQL + " AND C.TeleComunicacao=" + MSqlStr("X") + ")" + Chr(13)
            SQL = SQL + " WHERE G.Registro=I.GEMS" + Chr(13)
            SQL = SQL + " AND G.TipoGems=" + MSqlStr("1") + Chr(13)
            SQL = SQL + " AND G.DocumentoEspecie <>" + MSqlStr("CT") + ")" + Chr(13)
            SQL = SQL + " AND   P.Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
            SQL = SQL + " GROUP BY P.Data,P.Registro" + Chr(13)
            SQL = SQL + " ORDER BY P.Data,P.Registro" + Chr(13)
            '************************************************************************************************************************
            XTermometro.Visible = True
            XTermometro.Min = 0
            XTermometro.Value = 0
            XTermometro.Max = PSqlCount(SQL)
            XTermometro.Visible = True
            '************************************************************************************************************************
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    '****************************************************************************************************************
                    XTermometro.Value = XTermometro.Value + 1: DoEvents
                    '****************************************************************************************************************
                    Base = MVal(TblCons("VrBase"))
                    Pis = MVal(TblCons("VrPis"))
                    Cofins = MVal(TblCons("VrCofins"))
                    ValorContabil = MVal(TblCons("VrContabil"))
                    '****************************************************************************************************************
                    TotalBase = TotalBase + Base
                    TotalPis = TotalPis + Pis
                    TotalCofins = TotalCofins + Cofins
                    TotalValorContabil = TotalValorContabil + ValorContabil
                    TotalIpi = TotalIpi + Ipi
                    '****************************************************************************************************************
                    Ms = Format(TblCons("Data"), "DD/MM/YYYY") + " "
                    Ms = Ms + PFormat(Abs(Base), "9.999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(Pis), "999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(Cofins), "999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(Pis + Cofins), "999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(ValorContabil), "999.999.99#,##") + "C"
                    Lista.AddItem (Ms)
                    '****************************************************************************************************************
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '************************************************************************************************************************
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = "SUB-TOTAL    "
            Ms = Ms + PFormat(Abs(TotalBase), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis + TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalValorContabil), "999.999.99#,##") + "C"
            Lista.AddItem (Ms)
            '************************************************************************************************************************
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '************************************************************************************************************************
            TotalBaseApur = TotalBaseApur + TotalBase
            TotalPisApur = TotalPisApur + TotalPis
            TotalCofinsApur = TotalCofinsApur + TotalCofins
            TotalValorContabilApur = TotalValorContabilApur + TotalValorContabil
        End If
        
        If ChkTipo(1).Value = 1 Then
            '************************************************************************************************************************
            TotalBase = 0
            TotalPis = 0
            TotalCofins = 0
            TotalValorContabil = 0
            '************************************************************************************************************************
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = Left("-------- >>>>>> D E V O L U Ç Õ E S  C L I E N T E S <<<<<< " + String(95, "-"), 95): Lista.AddItem (Ms)
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = "   DATA            BASE TRIB.           PIS         COFINS          TOTAL  VALORCONTABIL": Lista.AddItem (Ms)
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '************************************************************************************************************************
            SQL = " SELECT "
            SQL = SQL + " P.Registro AS Registro," + Chr(13)
            SQL = SQL + " P.Data AS Data," + Chr(13)
            SQL = SQL + " SUM(I.PisBase) AS VrBase," + Chr(13)
            SQL = SQL + " SUM(I.PisImposto) AS VrPis," + Chr(13)
            SQL = SQL + " SUM(I.CofinsImposto) AS VrCofins," + Chr(13)
            SQL = SQL + " SUM(I.ValorContabil) AS VrContabil" + Chr(13)
            SQL = SQL + " FROM LivPisCofins P," + Chr(13)
            SQL = SQL + " LivPisCofinsPedidoDvCli I" + Chr(13)
            SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND   P.Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
            SQL = SQL + " GROUP BY P.Data,P.Registro" + Chr(13)
            SQL = SQL + " ORDER BY P.Data,P.Registro" + Chr(13)
            '************************************************************************************************************************
            XTermometro.Visible = True
            XTermometro.Min = 0
            XTermometro.Value = 0
            XTermometro.Max = PSqlCount(SQL)
            XTermometro.Visible = True
            '************************************************************************************************************************
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    '****************************************************************************************************************
                    XTermometro.Value = XTermometro.Value + 1: DoEvents
                    '****************************************************************************************************************
                    Base = MVal(TblCons("VrBase"))
                    Pis = MVal(TblCons("VrPis"))
                    Cofins = MVal(TblCons("VrCofins"))
                    ValorContabil = MVal(TblCons("VrContabil"))
                    '****************************************************************************************************************
                    TotalBase = TotalBase + Base
                    TotalPis = TotalPis + Pis
                    TotalCofins = TotalCofins + Cofins
                    TotalValorContabil = TotalValorContabil + ValorContabil
                    '****************************************************************************************************************
                    Ms = Format(TblCons("Data"), "DD/MM/YYYY") + " "
                    Ms = Ms + PFormat(Abs(Base), "9.999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(Pis), "999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(Cofins), "999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(Pis + Cofins), "999.999.99#,##") + "C"
                    Ms = Ms + PFormat(Abs(ValorContabil), "999.999.99#,##") + "C"
                    Lista.AddItem (Ms)
                    '****************************************************************************************************************
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '************************************************************************************************************************
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = "SUB-TOTAL    "
            Ms = Ms + PFormat(Abs(TotalBase), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis + TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalValorContabil), "999.999.99#,##") + "C"
            Lista.AddItem (Ms)
            '************************************************************************************************************************
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '************************************************************************************************************************
            TotalBaseApur = TotalBaseApur + TotalBase
            TotalPisApur = TotalPisApur + TotalPis
            TotalCofinsApur = TotalCofinsApur + TotalCofins
            TotalValorContabilApur = TotalValorContabilApur + TotalValorContabil
            '************************************************************************************************************************
        End If
        If ChkTipo(2).Value = 1 Then
            '************************************************************************************************************************
            TotalBase = 0
            TotalPis = 0
            TotalCofins = 0
            TotalValorContabil = 0
            '************************************************************************************************************************
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = Left("-------- >>>>>> F A T U R A M E N T O <<<<<< " + String(95, "-"), 95): Lista.AddItem (Ms)
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = "   DATA            BASE TRIB.           PIS         COFINS          TOTAL  VALORCONTABIL": Lista.AddItem (Ms)
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '************************************************************************************************************************
            SQL = " SELECT "
            SQL = SQL + " P.Registro AS Registro," + Chr(13)
            SQL = SQL + " P.Data AS Data," + Chr(13)
            SQL = SQL + " SUM(I.PisBase) AS VrBase," + Chr(13)
            SQL = SQL + " SUM(I.PisImposto) AS VrPis," + Chr(13)
            SQL = SQL + " SUM(I.CofinsImposto) AS VrCofins," + Chr(13)
            SQL = SQL + " SUM(I.ValorContabil) AS VrContabil" + Chr(13)
            SQL = SQL + " FROM LivPisCofins P," + Chr(13)
            SQL = SQL + " LivPisCofinsPedido I" + Chr(13)
            SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND   P.Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
            SQL = SQL + " GROUP BY P.Data,P.Registro" + Chr(13)
            SQL = SQL + " ORDER BY P.Data,P.Registro" + Chr(13)
            '************************************************************************************************************************
            XTermometro.Visible = True
            XTermometro.Min = 0
            XTermometro.Value = 0
            XTermometro.Max = PSqlCount(SQL)
            XTermometro.Visible = True
            '************************************************************************************************************************
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    '****************************************************************************************************************
                    XTermometro.Value = XTermometro.Value + 1: DoEvents
                    '****************************************************************************************************************
                    Base = MVal(TblCons("VrBase")) * -1
                    Pis = MVal(TblCons("VrPis")) * -1
                    Cofins = MVal(TblCons("VrCofins")) * -1
                    ValorContabil = MVal(TblCons("VrContabil")) * -1
                    '****************************************************************************************************************
                    TotalBase = TotalBase + Base
                    TotalPis = TotalPis + Pis
                    TotalCofins = TotalCofins + Cofins
                    TotalValorContabil = TotalValorContabil + ValorContabil
                    '****************************************************************************************************************
                    Ms = Format(TblCons("Data"), "DD/MM/YYYY") + " "
                    Ms = Ms + PFormat(Abs(Base), "9.999.999.99#,##") + "D"
                    Ms = Ms + PFormat(Abs(Pis), "999.999.99#,##") + "D"
                    Ms = Ms + PFormat(Abs(Cofins), "999.999.99#,##") + "D"
                    Ms = Ms + PFormat(Abs(Pis + Cofins), "999.999.99#,##") + "D"
                    Ms = Ms + PFormat(Abs(ValorContabil), "999.999.99#,##") + "D"
                    Lista.AddItem (Ms)
                    '****************************************************************************************************************
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '************************************************************************************************************************
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = "SUB-TOTAL    "
            Ms = Ms + PFormat(Abs(TotalBase), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalPis), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalCofins), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalPis + TotalCofins), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalValorContabil), "999.999.99#,##") + "D"
            Lista.AddItem (Ms)
            '************************************************************************************************************************
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '************************************************************************************************************************
            TotalBaseApur = TotalBaseApur + TotalBase
            TotalPisApur = TotalPisApur + TotalPis
            TotalCofinsApur = TotalCofinsApur + TotalCofins
            TotalValorContabilApur = TotalValorContabilApur + TotalValorContabil
            '************************************************************************************************************************
        End If
        If ChkTipo(3).Value = 1 Then
            '************************************************************************************************************************
            TotalBase = 0
            TotalPis = 0
            TotalCofins = 0
            TotalValorContabil = 0
            '************************************************************************************************************************
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = Left("-------- >>>>>> D E V O L U Ç Õ E S   F O R N E C E D O R E S <<<<<< " + String(95, "-"), 95): Lista.AddItem (Ms)
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = "   DATA            BASE TRIB.           PIS         COFINS          TOTAL  VALORCONTABIL": Lista.AddItem (Ms)
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '************************************************************************************************************************
            SQL = " SELECT "
            SQL = SQL + " P.Registro AS Registro," + Chr(13)
            SQL = SQL + " P.Data AS Data," + Chr(13)
            SQL = SQL + " SUM(I.PisBase) AS VrBase," + Chr(13)
            SQL = SQL + " SUM(I.PisImposto) AS VrPis," + Chr(13)
            SQL = SQL + " SUM(I.CofinsImposto) AS VrCofins," + Chr(13)
            SQL = SQL + " SUM(I.ValorContabil) AS VrContabil" + Chr(13)
            SQL = SQL + " FROM LivPisCofins P," + Chr(13)
            SQL = SQL + " LivPisCofinsPedidoDv I" + Chr(13)
            SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND   P.Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
            SQL = SQL + " GROUP BY P.Data,P.Registro" + Chr(13)
            SQL = SQL + " ORDER BY P.Data,P.Registro" + Chr(13)
            '************************************************************************************************************************
            XTermometro.Visible = True
            XTermometro.Min = 0
            XTermometro.Value = 0
            XTermometro.Max = PSqlCount(SQL)
            XTermometro.Visible = True
            '************************************************************************************************************************
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    '****************************************************************************************************************
                    XTermometro.Value = XTermometro.Value + 1: DoEvents
                    '****************************************************************************************************************
                    Base = MVal(TblCons("VrBase")) * -1
                    Pis = MVal(TblCons("VrPis")) * -1
                    Cofins = MVal(TblCons("VrCofins")) * -1
                    ValorContabil = MVal(TblCons("VrContabil")) * -1
                    '****************************************************************************************************************
                    TotalBase = TotalBase + Base
                    TotalPis = TotalPis + Pis
                    TotalCofins = TotalCofins + Cofins
                    TotalValorContabil = TotalValorContabil + ValorContabil
                    '****************************************************************************************************************
                    Ms = Format(TblCons("Data"), "DD/MM/YYYY") + " "
                    Ms = Ms + PFormat(Abs(Base), "9.999.999.99#,##") + "D"
                    Ms = Ms + PFormat(Abs(Pis), "999.999.99#,##") + "D"
                    Ms = Ms + PFormat(Abs(Cofins), "999.999.99#,##") + "D"
                    Ms = Ms + PFormat(Abs(Pis + Cofins), "999.999.99#,##") + "D"
                    Ms = Ms + PFormat(Abs(ValorContabil), "999.999.99#,##") + "D"
                    Lista.AddItem (Ms)
                    '****************************************************************************************************************
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '************************************************************************************************************************
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = "SUB-TOTAL    "
            Ms = Ms + PFormat(Abs(TotalBase), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalPis), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalCofins), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalPis + TotalCofins), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalValorContabil), "999.999.99#,##") + "D"
            Lista.AddItem (Ms)
            '************************************************************************************************************************
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '************************************************************************************************************************
            TotalBaseApur = TotalBaseApur + TotalBase
            TotalPisApur = TotalPisApur + TotalPis
            TotalCofinsApur = TotalCofinsApur + TotalCofins
            TotalValorContabilApur = TotalValorContabilApur + TotalValorContabil
            '************************************************************************************************************************
        End If
        If ChkTipo(4).Value = 1 Then
            '************************************************************************************************************************
            TotalBase = 0
            TotalPis = 0
            TotalCofins = 0
            TotalValorContabil = 0
            '************************************************************************************************************************
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = Left("-------- >>>>>> V E N D A S   E C F S <<<<<< " + String(95, "-"), 95): Lista.AddItem (Ms)
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = "   DATA            BASE TRIB.           PIS         COFINS          TOTAL  VALORCONTABIL": Lista.AddItem (Ms)
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '************************************************************************************************************************
            SQL = " SELECT "
            SQL = SQL + " P.Registro AS Registro," + Chr(13)
            SQL = SQL + " P.Data AS Data," + Chr(13)
            SQL = SQL + " SUM(I.PisBase) AS VrBase," + Chr(13)
            SQL = SQL + " SUM(I.PisImposto) AS VrPis," + Chr(13)
            SQL = SQL + " SUM(I.CofinsImposto) AS VrCofins," + Chr(13)
            SQL = SQL + " SUM(I.ValorContabil) AS VrContabil" + Chr(13)
            SQL = SQL + " FROM LivPisCofins P," + Chr(13)
            SQL = SQL + " LivPisCofinsEcf I" + Chr(13)
            SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND   P.Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
            SQL = SQL + " GROUP BY P.Data,P.Registro" + Chr(13)
            SQL = SQL + " ORDER BY P.Data,P.Registro" + Chr(13)
            '************************************************************************************************************************
            XTermometro.Visible = True
            XTermometro.Min = 0
            XTermometro.Value = 0
            XTermometro.Max = PSqlCount(SQL)
            XTermometro.Visible = True
            '************************************************************************************************************************
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    '****************************************************************************************************************
                    XTermometro.Value = XTermometro.Value + 1: DoEvents
                    '****************************************************************************************************************
                    Base = MVal(TblCons("VrBase")) * -1
                    Pis = MVal(TblCons("VrPis")) * -1
                    Cofins = MVal(TblCons("VrCofins")) * -1
                    ValorContabil = MVal(TblCons("VrContabil")) * -1
                    '****************************************************************************************************************
                    TotalBase = TotalBase + Base
                    TotalPis = TotalPis + Pis
                    TotalCofins = TotalCofins + Cofins
                    TotalValorContabil = TotalValorContabil + ValorContabil
                    '****************************************************************************************************************
                    Ms = Format(TblCons("Data"), "DD/MM/YYYY") + " "
                    Ms = Ms + PFormat(Abs(Base), "9.999.999.99#,##") + "D"
                    Ms = Ms + PFormat(Abs(Pis), "999.999.99#,##") + "D"
                    Ms = Ms + PFormat(Abs(Cofins), "999.999.99#,##") + "D"
                    Ms = Ms + PFormat(Abs(Pis + Cofins), "999.999.99#,##") + "D"
                    Ms = Ms + PFormat(Abs(ValorContabil), "999.999.99#,##") + "D"
                    Lista.AddItem (Ms)
                    '****************************************************************************************************************
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '************************************************************************************************************************
            Ms = String(95, " "): Lista.AddItem (Ms)
            Ms = "SUB-TOTAL    "
            Ms = Ms + PFormat(Abs(TotalBase), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalPis), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalCofins), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalPis + TotalCofins), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalValorContabil), "999.999.99#,##") + "D"
            Lista.AddItem (Ms)
            '************************************************************************************************************************
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '************************************************************************************************************************
            TotalBaseApur = TotalBaseApur + TotalBase
            TotalPisApur = TotalPisApur + TotalPis
            TotalCofinsApur = TotalCofinsApur + TotalCofins
            TotalValorContabilApur = TotalValorContabilApur + TotalValorContabil
            '************************************************************************************************************************
        End If
    End If
    If OptAnal(1).Value = True Then
        '************************************************************************************************************************
        XTermometro.Visible = True
        XTermometro.Min = 0
        XTermometro.Value = 0
        XTermometro.Max = 5
        '************************************************************************************************************************
        Ms = String(95, " "): Lista.AddItem (Ms)
        Ms = "TIPO MOVIMENTO     BASE TRIB.           PIS         COFINS          TOTAL  VALORCONTABIL": Lista.AddItem (Ms)
        Ms = String(95, "-"): Lista.AddItem (Ms)
        '************************************************************************************************************************
        If ChkTipo(0).Value = 1 Then
            '********************************************************************************************************************
            TotalBase = 0
            TotalPis = 0
            TotalCofins = 0
            TotalValorContabil = 0
            '********************************************************************************************************************
            Ms = "COMPRAS            ": Lista.AddItem (Ms)
            '********************************************************************************************************************
            SQL = " SELECT "
            SQL = SQL + " SUM(I.PisBase) AS VrBase," + Chr(13)
            SQL = SQL + " SUM(I.PisImposto) AS VrPis," + Chr(13)
            SQL = SQL + " SUM(I.CofinsImposto) AS VrCofins," + Chr(13)
            SQL = SQL + " SUM(I.ValorContabil) AS VrContabil" + Chr(13)
            SQL = SQL + " FROM LivPisCofins P," + Chr(13)
            SQL = SQL + " LivPisCofinsGems I" + Chr(13)
            SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND EXISTS ( Select 1 FROM EstGems G " + Chr(13)
            SQL = SQL + " INNER JOIN CadTipoMovimento C" + Chr(13)
            SQL = SQL + " ON ( G.TipoMovimento = C.Codigo " + Chr(13)
            SQL = SQL + " AND C.EnergiaEletrica Is Null" + Chr(13)
            SQL = SQL + " AND C.Transporte Is Null" + Chr(13)
            SQL = SQL + " AND C.TeleComunicacao Is Null)" + Chr(13)
            SQL = SQL + " WHERE G.Registro=I.GEMS" + Chr(13)
            SQL = SQL + " AND G.TipoGems=" + MSqlStr("1") + Chr(13)
            SQL = SQL + " AND G.DocumentoEspecie <>" + MSqlStr("CT") + ")" + Chr(13)
            SQL = SQL + " AND   P.Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
            '********************************************************************************************************************
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            XTermometro.Value = XTermometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Base = MVal(TblCons("VrBase"))
            Pis = MVal(TblCons("VrPis"))
            Cofins = MVal(TblCons("VrCofins"))
            ValorContabil = MVal(TblCons("VrContabil"))
            '********************************************************************************************************************
            TotalBase = TotalBase + Base
            TotalPis = TotalPis + Pis
            TotalCofins = TotalCofins + Cofins
            TotalValorContabil = TotalValorContabil + ValorContabil
            '********************************************************************************************************************
            Set TblCons = Nothing
            '********************************************************************************************************************
            Ms = "             "
            Ms = Ms + PFormat(Abs(TotalBase), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis + TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalValorContabil), "999.999.99#,##") + "C"
            Lista.AddItem (Ms)
            '********************************************************************************************************************
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '********************************************************************************************************************
            TotalBaseApur = TotalBaseApur + TotalBase
            TotalPisApur = TotalPisApur + TotalPis
            TotalCofinsApur = TotalCofinsApur + TotalCofins
            TotalValorContabilApur = TotalValorContabilApur + TotalValorContabil
            '********************************************************************************************************************
        End If
        
        If ChkTipo(5).Value = 1 Then
            '********************************************************************************************************************
            TotalBase = 0
            TotalPis = 0
            TotalCofins = 0
            TotalValorContabil = 0
            '********************************************************************************************************************
            Ms = "DESPESAS                ": Lista.AddItem (Ms)
            '********************************************************************************************************************
            '********************************************************************************************************************
            Ms = "   ENERGIA ELÉTRICA     ": Lista.AddItem (Ms)
            '********************************************************************************************************************
            
            SQL = " SELECT "
            SQL = SQL + " SUM(I.PisBase) AS VrBase," + Chr(13)
            SQL = SQL + " SUM(I.PisImposto) AS VrPis," + Chr(13)
            SQL = SQL + " SUM(I.CofinsImposto) AS VrCofins," + Chr(13)
            SQL = SQL + " SUM(I.ValorContabil) AS VrContabil" + Chr(13)
            SQL = SQL + " FROM LivPisCofins P," + Chr(13)
            SQL = SQL + " LivPisCofinsGems I" + Chr(13)
            SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND EXISTS ( Select 1 FROM EstGems G " + Chr(13)
            SQL = SQL + " INNER JOIN CadTipoMovimento C" + Chr(13)
            SQL = SQL + " ON ( G.TipoMovimento = C.Codigo " + Chr(13)
            SQL = SQL + " AND C.EnergiaEletrica=" + MSqlStr("X") + Chr(13)
            SQL = SQL + " AND C.Transporte Is Null" + Chr(13)
            SQL = SQL + " AND C.TeleComunicacao Is Null)" + Chr(13)
            SQL = SQL + " WHERE G.Registro=I.GEMS" + Chr(13)
            SQL = SQL + " AND G.TipoGems=" + MSqlStr("1") + Chr(13)
            SQL = SQL + " AND G.DocumentoEspecie <>" + MSqlStr("CT") + ")" + Chr(13)
            SQL = SQL + " AND   P.Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
            
            '********************************************************************************************************************
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            XTermometro.Value = XTermometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Base = MVal(TblCons("VrBase"))
            Pis = MVal(TblCons("VrPis"))
            Cofins = MVal(TblCons("VrCofins"))
            ValorContabil = MVal(TblCons("VrContabil"))
            '********************************************************************************************************************
            TotalBase = TotalBase + Base
            TotalPis = TotalPis + Pis
            TotalCofins = TotalCofins + Cofins
            TotalValorContabil = TotalValorContabil + ValorContabil
            '********************************************************************************************************************
            Set TblCons = Nothing
            '********************************************************************************************************************
            Ms = "             "
            Ms = Ms + PFormat(Abs(TotalBase), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis + TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalValorContabil), "999.999.99#,##") + "C"
            Lista.AddItem (Ms)
            '********************************************************************************************************************
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '********************************************************************************************************************
            TotalBaseApur = TotalBaseApur + TotalBase
            TotalPisApur = TotalPisApur + TotalPis
            TotalCofinsApur = TotalCofinsApur + TotalCofins
            TotalValorContabilApur = TotalValorContabilApur + TotalValorContabil
            '********************************************************************************************************************
            
            TotalBase = 0
            TotalPis = 0
            TotalCofins = 0
            TotalValorContabil = 0
            '********************************************************************************************************************
            Ms = "   TRANSPORTE     ": Lista.AddItem (Ms)
            '********************************************************************************************************************
            
            SQL = " SELECT "
            SQL = SQL + " SUM(I.PisBase) AS VrBase," + Chr(13)
            SQL = SQL + " SUM(I.PisImposto) AS VrPis," + Chr(13)
            SQL = SQL + " SUM(I.CofinsImposto) AS VrCofins," + Chr(13)
            SQL = SQL + " SUM(I.ValorContabil) AS VrContabil" + Chr(13)
            SQL = SQL + " FROM LivPisCofins P," + Chr(13)
            SQL = SQL + " LivPisCofinsGems I" + Chr(13)
            SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND EXISTS ( Select 1 FROM EstGems G " + Chr(13)
            SQL = SQL + " INNER JOIN CadTipoMovimento C" + Chr(13)
            SQL = SQL + " ON ( G.TipoMovimento = C.Codigo " + Chr(13)
            SQL = SQL + " AND C.EnergiaEletrica Is Null" + Chr(13)
            SQL = SQL + " AND C.Transporte=" + MSqlStr("X") + Chr(13)
            SQL = SQL + " AND C.TeleComunicacao Is Null)" + Chr(13)
            SQL = SQL + " WHERE G.Registro=I.GEMS" + Chr(13)
            SQL = SQL + " AND G.TipoGems=" + MSqlStr("1") + Chr(13)
            SQL = SQL + " AND G.DocumentoEspecie=" + MSqlStr("CT") + ")" + Chr(13)
            SQL = SQL + " AND   P.Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
            
            '********************************************************************************************************************
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            XTermometro.Value = XTermometro.Value + 1: DoEvents
            '********************************************************************************************************************
            If Not (TblCons.EOF) Then
                Base = MVal(TblCons("VrBase"))
                Pis = MVal(TblCons("VrPis"))
                Cofins = MVal(TblCons("VrCofins"))
                ValorContabil = MVal(TblCons("VrContabil"))
            Else
                Base = 0
                Pis = 0
                Cofins = 0
                ValorContabil = 0
            End If
            '********************************************************************************************************************
            TotalBase = TotalBase + Base
            TotalPis = TotalPis + Pis
            TotalCofins = TotalCofins + Cofins
            TotalValorContabil = TotalValorContabil + ValorContabil
            '********************************************************************************************************************
            Set TblCons = Nothing
            '********************************************************************************************************************
            Ms = "             "
            Ms = Ms + PFormat(Abs(TotalBase), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis + TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalValorContabil), "999.999.99#,##") + "C"
            Lista.AddItem (Ms)
            '********************************************************************************************************************
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '********************************************************************************************************************
            TotalBaseApur = TotalBaseApur + TotalBase
            TotalPisApur = TotalPisApur + TotalPis
            TotalCofinsApur = TotalCofinsApur + TotalCofins
            TotalValorContabilApur = TotalValorContabilApur + TotalValorContabil
            '********************************************************************************************************************
            
            TotalBase = 0
            TotalPis = 0
            TotalCofins = 0
            TotalValorContabil = 0
            '********************************************************************************************************************
            Ms = "   TELECOMUNICAÇÃO     ": Lista.AddItem (Ms)
            '********************************************************************************************************************
            SQL = " SELECT "
            SQL = SQL + " SUM(I.PisBase) AS VrBase," + Chr(13)
            SQL = SQL + " SUM(I.PisImposto) AS VrPis," + Chr(13)
            SQL = SQL + " SUM(I.CofinsImposto) AS VrCofins," + Chr(13)
            SQL = SQL + " SUM(I.ValorContabil) AS VrContabil" + Chr(13)
            SQL = SQL + " FROM LivPisCofins P," + Chr(13)
            SQL = SQL + " LivPisCofinsGems I" + Chr(13)
            SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND EXISTS ( Select 1 FROM EstGems G " + Chr(13)
            SQL = SQL + " INNER JOIN CadTipoMovimento C" + Chr(13)
            SQL = SQL + " ON ( G.TipoMovimento = C.Codigo " + Chr(13)
            SQL = SQL + " AND C.EnergiaEletrica Is Null" + Chr(13)
            SQL = SQL + " AND C.Transporte Is Null" + Chr(13)
            SQL = SQL + " AND C.TeleComunicacao=" + MSqlStr("X") + ")" + Chr(13)
            SQL = SQL + " WHERE G.Registro=I.GEMS" + Chr(13)
            SQL = SQL + " AND G.TipoGems=" + MSqlStr("1") + Chr(13)
            SQL = SQL + " AND G.DocumentoEspecie <>" + MSqlStr("CT") + ")" + Chr(13)
            SQL = SQL + " AND   P.Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
            '********************************************************************************************************************
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            XTermometro.Value = XTermometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Base = MVal(TblCons("VrBase"))
            Pis = MVal(TblCons("VrPis"))
            Cofins = MVal(TblCons("VrCofins"))
            ValorContabil = MVal(TblCons("VrContabil"))
            '********************************************************************************************************************
            TotalBase = TotalBase + Base
            TotalPis = TotalPis + Pis
            TotalCofins = TotalCofins + Cofins
            TotalValorContabil = TotalValorContabil + ValorContabil
            '********************************************************************************************************************
            Set TblCons = Nothing
            '********************************************************************************************************************
            Ms = "             "
            Ms = Ms + PFormat(Abs(TotalBase), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis + TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalValorContabil), "999.999.99#,##") + "C"
            Lista.AddItem (Ms)
            '********************************************************************************************************************
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '********************************************************************************************************************
            TotalBaseApur = TotalBaseApur + TotalBase
            TotalPisApur = TotalPisApur + TotalPis
            TotalCofinsApur = TotalCofinsApur + TotalCofins
            TotalValorContabilApur = TotalValorContabilApur + TotalValorContabil
            '********************************************************************************************************************
            'Ms = String(95, "-"): Lista.AddItem (Ms)
        End If
        
        If ChkTipo(1).Value = 1 Then
            '********************************************************************************************************************
            TotalBase = 0
            TotalPis = 0
            TotalCofins = 0
            TotalValorContabil = 0
            '********************************************************************************************************************
            Ms = "DEV.CLIENTE        ": Lista.AddItem (Ms)
            '********************************************************************************************************************
            SQL = " SELECT "
            SQL = SQL + " SUM(I.PisBase) AS VrBase," + Chr(13)
            SQL = SQL + " SUM(I.PisImposto) AS VrPis," + Chr(13)
            SQL = SQL + " SUM(I.CofinsImposto) AS VrCofins," + Chr(13)
            SQL = SQL + " SUM(I.ValorContabil) AS VrContabil" + Chr(13)
            SQL = SQL + " FROM LivPisCofins P," + Chr(13)
            SQL = SQL + " LivPisCofinsPedidoDvCli I" + Chr(13)
            SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND   P.Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
            '********************************************************************************************************************
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            XTermometro.Value = XTermometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Base = MVal(TblCons("VrBase"))
            Pis = MVal(TblCons("VrPis"))
            Cofins = MVal(TblCons("VrCofins"))
            ValorContabil = MVal(TblCons("VrContabil"))
            '********************************************************************************************************************
            TotalBase = TotalBase + Base
            TotalPis = TotalPis + Pis
            TotalCofins = TotalCofins + Cofins
            TotalValorContabil = TotalValorContabil + ValorContabil
            '********************************************************************************************************************
            Set TblCons = Nothing
            '********************************************************************************************************************
            Ms = "             "
            Ms = Ms + PFormat(Abs(TotalBase), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalPis + TotalCofins), "999.999.99#,##") + "C"
            Ms = Ms + PFormat(Abs(TotalValorContabil), "999.999.99#,##") + "C"
            Lista.AddItem (Ms)
            '********************************************************************************************************************
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '********************************************************************************************************************
            TotalBaseApur = TotalBaseApur + TotalBase
            TotalPisApur = TotalPisApur + TotalPis
            TotalCofinsApur = TotalCofinsApur + TotalCofins
            TotalValorContabilApur = TotalValorContabilApur + TotalValorContabil
            '********************************************************************************************************************
        End If
        If ChkTipo(2).Value = 1 Then
            '********************************************************************************************************************
            TotalBase = 0
            TotalPis = 0
            TotalCofins = 0
            TotalValorContabil = 0
            '********************************************************************************************************************
            Ms = "FATURAMENTO        ": Lista.AddItem (Ms)
            '********************************************************************************************************************
            SQL = " SELECT "
            SQL = SQL + " SUM(I.PisBase) AS VrBase," + Chr(13)
            SQL = SQL + " SUM(I.PisImposto) AS VrPis," + Chr(13)
            SQL = SQL + " SUM(I.CofinsImposto) AS VrCofins," + Chr(13)
            SQL = SQL + " SUM(I.ValorContabil) AS VrContabil" + Chr(13)
            SQL = SQL + " FROM LivPisCofins P," + Chr(13)
            SQL = SQL + " LivPisCofinsPedido I" + Chr(13)
            SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND   P.Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
            '********************************************************************************************************************
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            XTermometro.Value = XTermometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Base = MVal(TblCons("VrBase")) * -1
            Pis = MVal(TblCons("VrPis")) * -1
            Cofins = MVal(TblCons("VrCofins")) * -1
            ValorContabil = MVal(TblCons("VrContabil")) * -1
            '********************************************************************************************************************
            TotalBase = TotalBase + Base
            TotalPis = TotalPis + Pis
            TotalCofins = TotalCofins + Cofins
            TotalValorContabil = TotalValorContabil + ValorContabil
            '********************************************************************************************************************
            Set TblCons = Nothing
            '********************************************************************************************************************
            Ms = "             "
            Ms = Ms + PFormat(Abs(TotalBase), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalPis), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalCofins), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalPis + TotalCofins), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalValorContabil), "999.999.99#,##") + "D"
            Lista.AddItem (Ms)
            '********************************************************************************************************************
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '********************************************************************************************************************
            TotalBaseApur = TotalBaseApur + TotalBase
            TotalPisApur = TotalPisApur + TotalPis
            TotalCofinsApur = TotalCofinsApur + TotalCofins
            TotalValorContabilApur = TotalValorContabilApur + TotalValorContabil
            '********************************************************************************************************************
        End If
        If ChkTipo(3).Value = 1 Then
            '********************************************************************************************************************
            TotalBase = 0
            TotalPis = 0
            TotalCofins = 0
            TotalValorContabil = 0
            '********************************************************************************************************************
            Ms = "DEV.FORNECEDORES   ": Lista.AddItem (Ms)
            '********************************************************************************************************************
            SQL = " SELECT "
            SQL = SQL + " SUM(I.PisBase) AS VrBase," + Chr(13)
            SQL = SQL + " SUM(I.PisImposto) AS VrPis," + Chr(13)
            SQL = SQL + " SUM(I.CofinsImposto) AS VrCofins," + Chr(13)
            SQL = SQL + " SUM(I.ValorContabil) AS VrContabil" + Chr(13)
            SQL = SQL + " FROM LivPisCofins P," + Chr(13)
            SQL = SQL + " LivPisCofinsPedidoDv I" + Chr(13)
            SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND   P.Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
            '********************************************************************************************************************
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            XTermometro.Value = XTermometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Base = MVal(TblCons("VrBase")) * -1
            Pis = MVal(TblCons("VrPis")) * -1
            Cofins = MVal(TblCons("VrCofins")) * -1
            ValorContabil = MVal(TblCons("VrContabil")) * -1
            '********************************************************************************************************************
            TotalBase = TotalBase + Base
            TotalPis = TotalPis + Pis
            TotalCofins = TotalCofins + Cofins
            TotalValorContabil = TotalValorContabil + ValorContabil
            '********************************************************************************************************************
            Set TblCons = Nothing
            '********************************************************************************************************************
            Ms = "             "
            Ms = Ms + PFormat(Abs(TotalBase), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalPis), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalCofins), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalPis + TotalCofins), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalValorContabil), "999.999.99#,##") + "D"
            Lista.AddItem (Ms)
            '********************************************************************************************************************
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '********************************************************************************************************************
            TotalBaseApur = TotalBaseApur + TotalBase
            TotalPisApur = TotalPisApur + TotalPis
            TotalCofinsApur = TotalCofinsApur + TotalCofins
            TotalValorContabilApur = TotalValorContabilApur + TotalValorContabil
            '********************************************************************************************************************
        End If
        If ChkTipo(4).Value = 1 Then
            '********************************************************************************************************************
            TotalBase = 0
            TotalPis = 0
            TotalCofins = 0
            TotalValorContabil = 0
            '********************************************************************************************************************
            Ms = "VENDAS ECFS        ": Lista.AddItem (Ms)
            '********************************************************************************************************************
            SQL = " SELECT "
            SQL = SQL + " SUM(I.PisBase) AS VrBase," + Chr(13)
            SQL = SQL + " SUM(I.PisImposto) AS VrPis," + Chr(13)
            SQL = SQL + " SUM(I.CofinsImposto) AS VrCofins," + Chr(13)
            SQL = SQL + " SUM(I.ValorContabil) AS VrContabil" + Chr(13)
            SQL = SQL + " FROM LivPisCofins P," + Chr(13)
            SQL = SQL + " LivPisCofinsEcf I" + Chr(13)
            SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND   P.Data BETWEEN " + MsqlDat(TxtDatMin) + " AND " + MsqlDat(TxtDatMax) + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
            '********************************************************************************************************************
            XTermometro.Min = 0
            XTermometro.Value = 0
            XTermometro.Max = PSqlCount(SQL)
            XTermometro.Visible = True
            '********************************************************************************************************************
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            XTermometro.Value = XTermometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Base = MVal(TblCons("VrBase")) * -1
            Pis = MVal(TblCons("VrPis")) * -1
            Cofins = MVal(TblCons("VrCofins")) * -1
            ValorContabil = MVal(TblCons("VrContabil")) * -1
            '********************************************************************************************************************
            TotalBase = TotalBase + Base
            TotalPis = TotalPis + Pis
            TotalCofins = TotalCofins + Cofins
            TotalValorContabil = TotalValorContabil + ValorContabil
            '********************************************************************************************************************
            Set TblCons = Nothing
            '********************************************************************************************************************
            Ms = "             "
            Ms = Ms + PFormat(Abs(TotalBase), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalPis), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalCofins), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalPis + TotalCofins), "999.999.99#,##") + "D"
            Ms = Ms + PFormat(Abs(TotalValorContabil), "999.999.99#,##") + "D"
            Lista.AddItem (Ms)
            '********************************************************************************************************************
            Ms = String(95, "-"): Lista.AddItem (Ms)
            '********************************************************************************************************************
            TotalBaseApur = TotalBaseApur + TotalBase
            TotalPisApur = TotalPisApur + TotalPis
            TotalCofinsApur = TotalCofinsApur + TotalCofins
            TotalValorContabilApur = TotalValorContabilApur + TotalValorContabil
            '********************************************************************************************************************
        End If
    End If
    '****************************************************************************************************************************
    Ms = String(95, " "): Lista.AddItem (Ms)
    Ms = "TOTAL        "
    Ms = Ms + PFormat(Abs(TotalBaseApur), "999.999.99#,##") + MDC(TotalBaseApur)
    Ms = Ms + PFormat(Abs(TotalPisApur), "999.999.99#,##") + MDC(TotalPisApur)
    Ms = Ms + PFormat(Abs(TotalCofinsApur), "999.999.99#,##") + MDC(TotalCofinsApur)
    Ms = Ms + PFormat(Abs(TotalPisApur + TotalCofinsApur), "999.999.99#,##") + MDC(TotalPisApur + TotalCofinsApur)
    Ms = Ms + PFormat(Abs(TotalValorContabilApur), "999.999.99#,##") + MDC(TotalValorContabilApur)
    Lista.AddItem (Ms)
    '****************************************************************************************************************************
    Ms = String(95, "*"): Lista.AddItem (Ms)
    '****************************************************************************************************************************
    XTermometro.Visible = False
    LblLista.Visible = True
    Lista.Visible = True
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdDetalhar_Click()
    FrmLivPisDetalhar.Show
End Sub
Private Sub CmdImpOk_Click()
    Screen.MousePointer = vbHourglass
    Open "C:\LINNER\VIDEO" For Output As #1
    For A = 0 To Lista.ListCount - 1
        Print #1, Lista.List(A)
    Next A
    Close
    Screen.MousePointer = 0
    FrmReadMe.Show
End Sub
Private Sub CmdSair_Click()
    Unload Me
End Sub





