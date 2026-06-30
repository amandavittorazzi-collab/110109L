VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Begin VB.Form FrmVendaEcfExtemporaneo 
   Caption         =   "Manutenção de Vendas Extemporânea"
   ClientHeight    =   6420
   ClientLeft      =   60
   ClientTop       =   405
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
   Icon            =   "FrmVendaEcfExtemporaneo.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6420
   ScaleWidth      =   11475
   Begin Threed.SSFrame FraPrincipal 
      Height          =   6375
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      _Version        =   65536
      _ExtentX        =   20135
      _ExtentY        =   11245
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
      Begin VB.CheckBox ChkTodos 
         Caption         =   "Check1"
         Height          =   225
         Left            =   150
         TabIndex        =   20
         ToolTipText     =   "Marcar e Desmarcar Todos"
         Top             =   1050
         Width           =   255
      End
      Begin VB.TextBox TxtExtemporaneo 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   6600
         MaxLength       =   10
         TabIndex        =   6
         Top             =   4900
         Width           =   1530
      End
      Begin VB.ListBox ListaCupom 
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2790
         Left            =   100
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   15
         Top             =   1320
         Width           =   11200
      End
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   5160
         MaxLength       =   8
         TabIndex        =   13
         Top             =   700
         Width           =   850
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   5160
         Locked          =   -1  'True
         MaxLength       =   2
         TabIndex        =   10
         Top             =   300
         Width           =   420
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1150
         MaxLength       =   10
         TabIndex        =   2
         Top             =   300
         Width           =   1200
      End
      Begin VB.TextBox TxtEcf 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1150
         MaxLength       =   3
         TabIndex        =   4
         Top             =   700
         Width           =   630
      End
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   900
         Left            =   6300
         TabIndex        =   8
         ToolTipText     =   "Sair"
         Top             =   5400
         Width           =   5000
         _Version        =   65536
         _ExtentX        =   8819
         _ExtentY        =   1587
         _StockProps     =   78
         Caption         =   "&Sair"
         Outline         =   0   'False
         Picture         =   "FrmVendaEcfExtemporaneo.frx":030A
      End
      Begin Threed.SSCommand CmdGravarOk 
         Height          =   900
         Left            =   100
         TabIndex        =   7
         ToolTipText     =   "&Gravar e Gerar Novo Registro"
         Top             =   5400
         Width           =   5000
         _Version        =   65536
         _ExtentX        =   8819
         _ExtentY        =   1587
         _StockProps     =   78
         Caption         =   "&Gravar e Gerar Novo Registro"
         Outline         =   0   'False
         Picture         =   "FrmVendaEcfExtemporaneo.frx":0624
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Valor Selecionado :"
         Height          =   210
         Left            =   7160
         TabIndex        =   18
         Top             =   4410
         Width           =   1410
      End
      Begin VB.Label LblSelecionado 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   8790
         TabIndex        =   19
         Top             =   4380
         Width           =   1845
      End
      Begin VB.Label LblValorTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   8790
         TabIndex        =   17
         Top             =   4140
         Width           =   1850
      End
      Begin VB.Label LblValorTotalTit 
         AutoSize        =   -1  'True
         Caption         =   "&Valor Total :"
         Height          =   210
         Left            =   7160
         TabIndex        =   16
         Top             =   4140
         Width           =   870
      End
      Begin VB.Label LblExtemporaneo 
         AutoSize        =   -1  'True
         Caption         =   "&Data para Extemporâneo :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2595
         TabIndex        =   5
         Top             =   4900
         Width           =   2985
      End
      Begin VB.Label LblTitulo 
         BackColor       =   &H80000002&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "   CHAVE DE ACESSO                                  MODELO       CUPOM      SITUACAO           TOTAL"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   255
         Left            =   100
         TabIndex        =   14
         Top             =   1050
         Width           =   11200
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   4260
         TabIndex        =   12
         Top             =   700
         Width           =   690
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   4260
         TabIndex        =   9
         Top             =   300
         Width           =   720
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   5580
         TabIndex        =   11
         Top             =   300
         Width           =   4755
      End
      Begin VB.Label LblData 
         AutoSize        =   -1  'True
         Caption         =   "&Data :"
         Height          =   210
         Left            =   100
         TabIndex        =   1
         Top             =   300
         Width           =   420
      End
      Begin VB.Label LblEcf 
         AutoSize        =   -1  'True
         Caption         =   "&Num.da ECF :"
         Height          =   210
         Left            =   100
         TabIndex        =   3
         Top             =   700
         Width           =   960
      End
   End
End
Attribute VB_Name = "FrmVendaEcfExtemporaneo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim ClickOk As Boolean
Dim NewRegistro As String
Private Sub Form_Load()
   '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    TxtEmpresa = TblWorkEmp("Empresa")
    DescricaoEmpresa
End Sub
Private Sub DescricaoEmpresa()
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
    Set TblConsCep = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsCep.EOF) Then
        LblEmpresaDescricao.Caption = TblCons("Nome") + "-" + TblConsCep("UF")
    End If
    Set TblConsCep = Nothing
End Sub
Private Sub Limpa_Campos()
    TxtData = ""
    TxtEcf = ""
    TxtExtemporaneo = ""
    TxtRegistro = ""
    LblValorTotal = ""
    ListaCupom.Clear
End Sub
Private Sub TxtData_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtData.SelStart = 0
    TxtData.SelLength = Len(TxtData)
    TxtData.BackColor = &H80000016
End Sub
Private Sub TxtData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistro = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistro
        FrmGridVendaEcf.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtData_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtData.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
    If Len(TxtData) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtData: Mascara: TxtData = MascRet
    End If
End Sub
Private Sub TxtEcf_GotFocus()
    If TxtData = "" Then
       TxtData.SetFocus
       Exit Sub
    End If
    TxtEcf.SelStart = 0
    TxtEcf.SelLength = Len(TxtEcf)
    TxtEcf.BackColor = &H80000016
End Sub
Private Sub TxtEcf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEcf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtData.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEcf_LostFocus()
    TxtEcf.BackColor = &H80000005
    If Len(TxtEcf) <> 0 Then
        MascTip = "###": MascCpo = TxtEcf: Mascara: TxtEcf = MascRet
        CarregaEcf
    End If
End Sub
Private Sub CarregaEcf()
    SQL = "SELECT * FROM VendaEcf" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
    SQL = SQL + " AND   Data    = " + MSqlDat(TxtData) + Chr(13)
    SQL = SQL + " AND   Ecf     = " + MSqlStr(TxtEcf) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TxtRegistro = TblCons("Registro")
        TxtExtemporaneo = Format(TblCons("Extemporaneo"), "DD/MM/YYYY")
        CarregaCupons
    Else
        TxtRegistro = ""
        MsgBox "Registro Não Cadastrado", vbExclamation, "Atenção ! ! !"
        TxtData.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtRegistro_GotFocus()
    TxtRegistro = PFormat(TxtRegistro, "########")
    MensStatusBar "[F1]-Grid"
    TxtRegistro.SelStart = 0
    TxtRegistro.SelLength = Len(TxtRegistro)
    TxtRegistro.BackColor = &H80000016
End Sub
Private Sub TxtRegistro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistro = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistro
        FrmGridVendaEcf.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegistro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtData.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegistro_LostFocus()
    TxtRegistro.BackColor = &H80000005
    MensStatusBar ""
    If FocoPoint = True Then Exit Sub
    If TxtRegistro = "" Then Exit Sub
    MascTip = "########": MascCpo = TxtRegistro: Mascara: TxtRegistro = TblWorkEmp("Empresa") + Mid(MascRet, 3)
    SQL = "SELECT * FROM VendaEcf WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
    If Not (TblVendaEcf.EOF) Then
        TxtData = Format(TblVendaEcf("Data"), "DD/MM/YYYY")
        TxtEcf = TblVendaEcf("Ecf")
        TxtExtemporaneo = Format(TblVendaEcf("Extemporaneo"), "DD/MM/YYYY")
        CarregaCupons
        TxtExtemporaneo.SetFocus
    Else
       Me.Hide: MsgBox "Não Cadastrado", vbExclamation, "Atenção ! ! !": Me.Show: DoEvents
    End If
    Set TblVendaEcf = Nothing
End Sub
Private Sub CarregaCupons()
    Screen.MousePointer = vbHourglass
    ListaCupom.Clear
    SQL = "SELECT * FROM VendaEcfCupom WHERE Registro = " + MSqlStr(TxtRegistro) + " ORDER BY Cupom"
    Set TblVendaEcfCupom = AbreTabela.SqlSELECT(SQL)
    If Not (TblVendaEcfCupom.EOF) Then
        TblVendaEcfCupom.MoveFirst
        While Not (TblVendaEcfCupom.EOF)
            SQL = "SELECT Chave_Acesso FROM VendaEcfCupomNfce WHERE Registro = " + MSqlStr(TxtRegistro) + " AND Cupom = " + MSqlStr(TblVendaEcfCupom("Cupom"))
            Set TblVendaEcfCupomNfce = AbreTabela.SqlSELECT(SQL)
            Ms = ""
            Ms = Ms + TblVendaEcfCupomNfce("Chave_Acesso") + "       "
            Ms = Ms + Mid(TblVendaEcfCupomNfce("Chave_Acesso"), 21, 2) + "       "
            Ms = Ms + TblVendaEcfCupom("Cupom") + "       "
            Ms = Ms + TblVendaEcfCupom("Situacao") + "         "
            Ms = Ms + PFormat(TblVendaEcfCupom("Total"), "999.99#,##")
            ListaCupom.AddItem (Ms)
            TblVendaEcfCupom.MoveNext
        Wend
    End If
    Set TblVendaEcfCupom = Nothing
    Nt = 0
    For A = 0 To ListaCupom.ListCount - 1
        Nt = Nt + MVal(Mid(ListaCupom.List(A), 86, 12))
    Next A
    LblValorTotal = PFormat(Nt, "999.99#,##")
    Screen.MousePointer = 0
End Sub
Private Sub ChkTodos_Click()
    ClickOk = True
    If ChkTodos.Value = 1 Then
       For A = 0 To ListaCupom.ListCount - 1
           ListaCupom.Selected(A) = True
       Next A
    Else
       For A = 0 To ListaCupom.ListCount - 1
           ListaCupom.Selected(A) = False
       Next A
    End If
    ListaCupom.TopIndex = 0
    ListaCupom.ListIndex = -1
    ClickOk = False
    Nt = 0
    For A = 0 To ListaCupom.ListCount - 1
        If ListaCupom.Selected(A) = True Then
           Nt = Nt + MVal(Mid(ListaCupom.List(A), 86, 12))
        End If
    Next A
    LblSelecionado = PFormat(Nt, "999.99#,##")
End Sub
Private Sub ListaCupom_Click()
    Dim Nt As Double
    If ClickOk = True Then Exit Sub
    Nt = 0
    For A = 0 To ListaCupom.ListCount - 1
        If ListaCupom.Selected(A) = True Then
           Nt = Nt + MVal(Mid(ListaCupom.List(A), 86, 12))
        End If
    Next A
    LblSelecionado = PFormat(Nt, "999.99#,##")
End Sub
Private Sub TxtExtemporaneo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtExtemporaneo.SelStart = 0
    TxtExtemporaneo.SelLength = Len(TxtExtemporaneo)
    TxtExtemporaneo.BackColor = &H80000016
End Sub
Private Sub TxtExtemporaneo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistro = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistro
        FrmGridVendaEcf.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtExtemporaneo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtData.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtExtemporaneo_LostFocus()
    TxtExtemporaneo.BackColor = &H80000005
    If Len(TxtExtemporaneo) <> 0 Then
        Set Foco = Me.TxtExtemporaneo
        MascTip = "##/##/####": MascCpo = TxtExtemporaneo: Mascara: TxtExtemporaneo = MascRet
    End If
End Sub
Private Sub CmdGravarOk_Click()
    If TxtRegistro = "" Then
       TxtData.SetFocus
       Exit Sub
    End If
    If TxtExtemporaneo = "" Then
       TxtExtemporaneo.SetFocus
       Exit Sub
    End If
    If MVal(LblSelecionado) = 0 Then
        ListaCupom.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Msg = MsgBox("O PROCESSO NÃO PODERÁ SER CANCELADO  !!!" + Chr(13) + Chr(13) + "Deseja realmente Gerar o Registro Extemporâneo ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
    If Msg = vbNo Then
       Exit Sub
    End If
    '****************************************************************************************************************************
    GerarRegistro
    '****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    Limpa_Campos
    TxtData.SetFocus
    Exit Sub
End Sub
Private Sub GerarRegistro()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    SQL = "SELECT Max(Registro) AS Registro FROM VendaEcf" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
    NewRegistro = CStr(Val(TblVendaEcf("Registro")) + 1)
    NewRegistro = PFormat(NewRegistro, "########")
    Set TblVendaEcf = Nothing
    '*******************************************************************************************************************************
    '*********************************************** VENDAECF **********************************************************************
    '*******************************************************************************************************************************
    SQL = " DROP TABLE VendaEcfExtTmp " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE VendaEcfExtTmp AS " + Chr(13)
    SQL = SQL + " SELECT * FROM VendaEcf WHERE Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE VendaEcfExtTmp SET " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(NewRegistro) + "," + Chr(13)
    SQL = SQL + " Data = " + MSqlStr(TxtExtemporaneo) + "," + Chr(13)
    SQL = SQL + " Extemporaneo = " + MSqlStr(TxtExtemporaneo) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO VendaEcf" + Chr(13)
    SQL = SQL + " SELECT * FROM VendaEcfExtTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    '*********************************************** VENDAECFCUPOM **************************************************************
    '****************************************************************************************************************************
    SQL = " DROP TABLE VendaEcfExtTmp " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE VendaEcfExtTmp AS " + Chr(13)
    SQL = SQL + " SELECT * FROM VendaEcfCupom WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    SQL = SQL + PLstSel("A", ListaCupom, 9, "M61", True, "Cupom") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE VendaEcfExtTmp SET " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(NewRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO VendaEcfCupom" + Chr(13)
    SQL = SQL + " SELECT * FROM VendaEcfExtTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    '*********************************************** VENDAECFCUPOMITEM **********************************************************
    '****************************************************************************************************************************
    SQL = " DROP TABLE VendaEcfExtTmp " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE VendaEcfExtTmp AS " + Chr(13)
    SQL = SQL + " SELECT * FROM VendaEcfCupomItem WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    SQL = SQL + PLstSel("A", ListaCupom, 9, "M61", True, "Cupom") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE VendaEcfExtTmp SET " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(NewRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO VendaEcfCupomItem" + Chr(13)
    SQL = SQL + " SELECT * FROM VendaEcfExtTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    '*********************************************** VENDAECFCUPOMNFCE **********************************************************
    '****************************************************************************************************************************
    SQL = " DROP TABLE VendaEcfExtTmp " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE VendaEcfExtTmp AS " + Chr(13)
    SQL = SQL + " SELECT * FROM VendaEcfCupomNfce WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    SQL = SQL + PLstSel("A", ListaCupom, 9, "M61", True, "Cupom") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE VendaEcfExtTmp SET " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(NewRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO VendaEcfCupomNfce" + Chr(13)
    SQL = SQL + " SELECT * FROM VendaEcfExtTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    '*********************************************** VENDAECFPROD ***************************************************************
    '****************************************************************************************************************************
    SQL = " DROP TABLE VendaEcfExtTmp " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE VendaEcfExtTmp AS " + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Produto," + Chr(13)
    SQL = SQL + " SUM (Quantidade) AS Quantidade," + Chr(13)
    SQL = SQL + " DECODE (SUM (Quantidade),0,0,ROUND(SUM (Total)/SUM (Quantidade),2)) AS Unitario," + Chr(13)
    SQL = SQL + " SUM (Total) AS Total" + Chr(13)
    SQL = SQL + " FROM   VendaEcfCupomItem" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Produto" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE VendaEcfExtTmp SET " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(NewRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO VendaEcfProd" + Chr(13)
    SQL = SQL + " SELECT * FROM VendaEcfExtTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************

    '****************************************************************************************************************************
    '*********************************************** VENDAECFFISCAIS ************************************************************
    '****************************************************************************************************************************
    SQL = " DROP TABLE VendaEcfExtTmp " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE VendaEcfExtTmp AS " + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Aliquota," + Chr(13)
    SQL = SQL + " SUM (BaseIcms) AS IcmsBase," + Chr(13)
    SQL = SQL + " SUM (" + Chr(13)
    SQL = SQL + " CASE" + Chr(13)
    SQL = SQL + "     WHEN SUBSTR (Cfop,2,3) IN ('405') THEN ValorIcms" + Chr(13)
    SQL = SQL + "     ELSE 0" + Chr(13)
    SQL = SQL + " END" + Chr(13)
    SQL = SQL + "     ) AS IcmsSt," + Chr(13)
    SQL = SQL + " SUM (" + Chr(13)
    SQL = SQL + " CASE" + Chr(13)
    SQL = SQL + "     WHEN Aliquota = 0 AND   SUBSTR (Cfop,2,3) IN ('102') THEN Total" + Chr(13)
    SQL = SQL + "     ELSE 0" + Chr(13)
    SQL = SQL + " END" + Chr(13)
    SQL = SQL + "     ) AS IcmsIsento," + Chr(13)
    SQL = SQL + " SUM (" + Chr(13)
    SQL = SQL + " CASE" + Chr(13)
    SQL = SQL + "     WHEN SUBSTR (Cfop,2,3) IN ('405') THEN Total" + Chr(13)
    SQL = SQL + "     ELSE 0" + Chr(13)
    SQL = SQL + " END" + Chr(13)
    SQL = SQL + "     ) AS IcmsOutras," + Chr(13)
    SQL = SQL + " 0 AS IpiBase," + Chr(13)
    SQL = SQL + " 0 AS IpiIsento," + Chr(13)
    SQL = SQL + " 0 AS IpiOutras," + Chr(13)
    SQL = SQL + " 0 AS IpiCredito," + Chr(13)
    SQL = SQL + " '001' AS TipoMovimento," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " '0000' AS Decreto," + Chr(13)
    SQL = SQL + " SUM (ValorIcms) AS IcmsImposto," + Chr(13)
    SQL = SQL + " SUM (PisBase) AS PisBase," + Chr(13)
    SQL = SQL + " SUM (Pis) AS Pis," + Chr(13)
    SQL = SQL + " SUM (CofinsBase) AS CofinsBase," + Chr(13)
    SQL = SQL + " SUM (Cofins) AS Cofins," + Chr(13)
    SQL = SQL + " Cst," + Chr(13)
    SQL = SQL + " NULL AS   IcmsBaseSimples," + Chr(13)
    SQL = SQL + " NULL AS   AliquotasImples," + Chr(13)
    SQL = SQL + " NULL AS   IcmsImpostoSimples" + Chr(13)
    SQL = SQL + " FROM   VendaEcfCupomItem" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Aliquota," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " Cst" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE VendaEcfExtTmp SET " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(NewRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO VendaEcfFiscais" + Chr(13)
    SQL = SQL + " SELECT * FROM VendaEcfExtTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************


    '****************************************************************************************************************************
    '*********************************************** VENDAECF *******************************************************************
    '****************************************************************************************************************************
    SQL = " UPDATE VendaEcf A SET " + Chr(13)
    SQL = SQL + "A.ValorContabil  = (SELECT SUM(B.Total)          FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.ValorTotal     = (SELECT SUM(B.Total)          FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.Icms           = (SELECT SUM(B.ValorIcms)      FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.BaseIcms       = (SELECT SUM(B.BaseIcms)       FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.BaseIcmsSt     = (SELECT SUM(B.Total)          FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro SUBSTR (B.Cfop,2,3) IN ('405'))" + "," + Chr(13)
    SQL = SQL + "A.Cancelado      = (SELECT SUM(B.Cancelados)     FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro SUBSTR (B.Cfop,2,3) IN ('405'))" + "," + Chr(13)
    SQL = SQL + "A.ValorGlobal    = (SELECT SUM(B.Total)          FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.DescontoRateio = (SELECT SUM(B.Desconto)       FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.GtFinal        = (SELECT SUM(B.Total)          FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.VendaBruta     = (SELECT SUM(B.Total)          FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.BasePis        = (SELECT SUM(B.PisBase)        FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.ValorPis       = (SELECT SUM(B.Pis)            FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.BaseCofins     = (SELECT SUM(B.CofinsBase)     FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.ValorCofins    = (SELECT SUM(B.CoFins)         FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + " " + Chr(13)
    SQL = SQL + " WHERE A.Registro = " + MSqlStr(NewRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    

    

    '*******************************************************************************************************************************
    '*********************************************** AJUSTAR REGISTRO PRINCIPAL ****************************************************
    '*******************************************************************************************************************************
    

    
    '****************************************************************************************************************************
    '*********************************************** VENDAECFCUPOM **************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE VendaEcfCupom WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    SQL = SQL + PLstSel("A", ListaCupom, 9, "M61", True, "Cupom") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    '*********************************************** VENDAECFCUPOMITEM **********************************************************
    '****************************************************************************************************************************
    SQL = " DELETE VendaEcfCupomItem WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    SQL = SQL + PLstSel("A", ListaCupom, 9, "M61", True, "Cupom") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    '*********************************************** VENDAECFCUPOMNFCE **********************************************************
    '****************************************************************************************************************************
    SQL = " DELETE VendaEcfCupomNfce WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    SQL = SQL + PLstSel("A", ListaCupom, 9, "M61", True, "Cupom") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    '*********************************************** VENDAECFPROD ***************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE VendaEcfProd WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO VendaEcfProd" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Produto," + Chr(13)
    SQL = SQL + " SUM (Quantidade) AS Quantidade," + Chr(13)
    SQL = SQL + " DECODE (SUM (Quantidade),0,0,ROUND(SUM (Total)/SUM (Quantidade),2)) AS Unitario," + Chr(13)
    SQL = SQL + " SUM (Total) AS Total" + Chr(13)
    SQL = SQL + " FROM   VendaEcfCupomItem" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Produto" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    '*********************************************** VENDAECFFISCAIS ************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE VendaEcfFiscais WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO VendaEcfFiscais" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Aliquota," + Chr(13)
    SQL = SQL + " SUM (BaseIcms) AS IcmsBase," + Chr(13)
    SQL = SQL + " SUM (" + Chr(13)
    SQL = SQL + " CASE" + Chr(13)
    SQL = SQL + "     WHEN SUBSTR (Cfop,2,3) IN ('405') THEN ValorIcms" + Chr(13)
    SQL = SQL + "     ELSE 0" + Chr(13)
    SQL = SQL + " END" + Chr(13)
    SQL = SQL + "     ) AS IcmsSt," + Chr(13)
    SQL = SQL + " SUM (" + Chr(13)
    SQL = SQL + " CASE" + Chr(13)
    SQL = SQL + "     WHEN Aliquota = 0 AND   SUBSTR (Cfop,2,3) IN ('102') THEN Total" + Chr(13)
    SQL = SQL + "     ELSE 0" + Chr(13)
    SQL = SQL + " END" + Chr(13)
    SQL = SQL + "     ) AS IcmsIsento," + Chr(13)
    SQL = SQL + " SUM (" + Chr(13)
    SQL = SQL + " CASE" + Chr(13)
    SQL = SQL + "     WHEN SUBSTR (Cfop,2,3) IN ('405') THEN Total" + Chr(13)
    SQL = SQL + "     ELSE 0" + Chr(13)
    SQL = SQL + " END" + Chr(13)
    SQL = SQL + "     ) AS IcmsOutras," + Chr(13)
    SQL = SQL + " 0 AS IpiBase," + Chr(13)
    SQL = SQL + " 0 AS IpiIsento," + Chr(13)
    SQL = SQL + " 0 AS IpiOutras," + Chr(13)
    SQL = SQL + " 0 AS IpiCredito," + Chr(13)
    SQL = SQL + " '001' AS TipoMovimento," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " '0000' AS Decreto," + Chr(13)
    SQL = SQL + " SUM (ValorIcms) AS IcmsImposto," + Chr(13)
    SQL = SQL + " SUM (PisBase) AS PisBase," + Chr(13)
    SQL = SQL + " SUM (Pis) AS Pis," + Chr(13)
    SQL = SQL + " SUM (CofinsBase) AS CofinsBase," + Chr(13)
    SQL = SQL + " SUM (Cofins) AS Cofins," + Chr(13)
    SQL = SQL + " Cst," + Chr(13)
    SQL = SQL + " NULL AS   IcmsBaseSimples," + Chr(13)
    SQL = SQL + " NULL AS   AliquotasImples," + Chr(13)
    SQL = SQL + " NULL AS   IcmsImpostoSimples" + Chr(13)
    SQL = SQL + " FROM   VendaEcfCupomItem" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Aliquota," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " Cst" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************


    '****************************************************************************************************************************
    '*********************************************** VENDAECF *******************************************************************
    '****************************************************************************************************************************
    SQL = " UPDATE VendaEcf A SET " + Chr(13)
    SQL = SQL + "A.ValorContabil  = (SELECT SUM(B.Total)          FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.ValorTotal     = (SELECT SUM(B.Total)          FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.Icms           = (SELECT SUM(B.ValorIcms)      FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.BaseIcms       = (SELECT SUM(B.BaseIcms)       FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.BaseIcmsSt     = (SELECT SUM(B.Total)          FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro SUBSTR (B.Cfop,2,3) IN ('405'))" + "," + Chr(13)
    SQL = SQL + "A.Cancelado      = (SELECT SUM(B.Cancelados)     FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro SUBSTR (B.Cfop,2,3) IN ('405'))" + "," + Chr(13)
    SQL = SQL + "A.ValorGlobal    = (SELECT SUM(B.Total)          FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.DescontoRateio = (SELECT SUM(B.Desconto)       FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.GtFinal        = (SELECT SUM(B.Total)          FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.VendaBruta     = (SELECT SUM(B.Total)          FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.BasePis        = (SELECT SUM(B.PisBase)        FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.ValorPis       = (SELECT SUM(B.Pis)            FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.BaseCofins     = (SELECT SUM(B.CofinsBase)     FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + "," + Chr(13)
    SQL = SQL + "A.ValorCofins    = (SELECT SUM(B.CoFins)         FROM VendaEcfCupomItem B WHERE B.Registro = A.Registro)" + " " + Chr(13)
    SQL = SQL + " WHERE A.Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************

    
    '****************************************************************************************************************************
   'Arquivo.CommitTrans
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub


