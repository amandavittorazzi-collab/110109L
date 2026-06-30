VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmMnuWorkEmp 
   BorderStyle     =   0  'None
   Caption         =   "Seleção de Empresa e Data de Serviço"
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   5205
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmMnuWorkEmp.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   3600
   ScaleWidth      =   5205
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H80000002&
      BorderStyle     =   0  'None
      Height          =   435
      Left            =   90
      TabIndex        =   11
      Top             =   120
      Width           =   5010
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H80000002&
         BackStyle       =   0  'Transparent
         Caption         =   "Selecionar a Empresa e Data de Serviço"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   255
         Left            =   405
         TabIndex        =   12
         Top             =   90
         Width           =   4200
      End
   End
   Begin Threed.SSFrame SSFrame1 
      Height          =   2955
      Left            =   2600
      TabIndex        =   0
      Top             =   540
      Width           =   2520
      _Version        =   65536
      _ExtentX        =   4445
      _ExtentY        =   5212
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
      Begin VB.ComboBox TxtCodigo 
         Height          =   330
         Left            =   90
         TabIndex        =   4
         Text            =   "Combo1"
         Top             =   870
         Width           =   645
      End
      Begin VB.CommandButton CmdOk 
         Caption         =   "&OK"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   840
         Left            =   120
         Picture         =   "FrmMnuWorkEmp.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Assumir Empresa e Data"
         Top             =   2010
         Width           =   2325
      End
      Begin VB.TextBox TxtSenha 
         Alignment       =   2  'Center
         Height          =   360
         IMEMode         =   3  'DISABLE
         Left            =   90
         MaxLength       =   16
         PasswordChar    =   "*"
         TabIndex        =   2
         ToolTipText     =   "Sistema = EMPRESA  Formulario = SELECAO"
         Top             =   300
         Width           =   2350
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   360
         Left            =   90
         TabIndex        =   7
         Top             =   1470
         Width           =   2350
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Senha :"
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
         Height          =   210
         Left            =   90
         TabIndex        =   1
         Top             =   105
         Width           =   600
      End
      Begin VB.Label Label2 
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
         ForeColor       =   &H000000FF&
         Height          =   210
         Left            =   90
         TabIndex        =   6
         Top             =   1260
         Width           =   435
      End
      Begin VB.Label LblFantasia 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   750
         TabIndex        =   5
         Top             =   870
         Width           =   1680
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Empresa :"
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
         Height          =   210
         Left            =   90
         TabIndex        =   3
         Top             =   675
         Width           =   825
      End
   End
   Begin MSComCtl2.MonthView Calendario 
      Height          =   2520
      Left            =   90
      TabIndex        =   8
      Top             =   600
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   4445
      _Version        =   393216
      ForeColor       =   -2147483640
      BackColor       =   -2147483646
      BorderStyle     =   1
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ShowToday       =   0   'False
      StartOfWeek     =   128188417
      TitleBackColor  =   -2147483646
      TitleForeColor  =   -2147483643
      TrailingForeColor=   33023
      CurrentDate     =   37060
   End
   Begin VB.Label Label5 
      Caption         =   "Label5"
      Height          =   30
      Left            =   930
      TabIndex        =   13
      Top             =   2220
      Width           =   105
   End
   Begin VB.Label LblHoje 
      Alignment       =   2  'Center
      BackColor       =   &H000000FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Hoje :  06/10/2004"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   120
      TabIndex        =   10
      ToolTipText     =   "Click aqui para assumir a data de Hoje"
      Top             =   3120
      Width           =   2385
   End
End
Attribute VB_Name = "FrmMnuWorkEmp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Senha As String
Dim EmpresaAnterior As String
Private Sub Form_Load()
     '****************************************************************************************************************************
     Dim FormsAberto As Form
     Dim Formulario As String
     ControlFormOk = False
     For Tentativa = 1 To Forms.Count + 5
         On Error Resume Next
         For A = 0 To Forms.Count
             Set FormsAberto = Forms(A)
             Formulario = UCase(Forms(A).Name)
             If Not (Left(Formulario, 3) = "MDI" Or Formulario = UCase("FrmMnuWorkemp")) Then
                 Unload FormsAberto
             End If
         Next A
         On Error GoTo 0
     Next Tentativa
     '****************************************************************************************************************************
     ServerOk = "OK"
     Calendario.Value = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
     TxtData = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
     LblHoje = "Hoje : " + Format(Date, "DD/MM/YYYY")
     MDIForm1.StatusBar1.Panels(3) = CStr(MNull(TblWorkEmp("Empresa"))) + " - " + TblWorkEmp("Fantasia") + " - " + CStr(Format(TxtData, "DD/MM/YY"))
     MDIForm1.LblData = CStr(Format(TxtData, "DD/MM/YY"))
     '****************************************************************************************************************************
     TxtCodigo.Clear
     '****************************************************************************************************************************
     If MVal(EmpresaFixa) <> 0 Then
         SQL = " SELECT Codigo,Fantasia FROM CadEmpresa "
         SQL = SQL + " WHERE Codigo = " + MSqlStr(EmpresaFixa)
         Set TblCons = AbreTabela.SqlSELECT(SQL)
         TxtCodigo.AddItem (TblCons("Codigo") + "  " + TblCons("Fantasia"))
         Set TblCons = Nothing
         TxtCodigo = EmpresaFixa
         '************************************************************************************************************************
         SQL = " SELECT Fantasia FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
         Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
         SQL = "UPDATE " + "T" + UsuarioCodigo + "_WorkEmp SET "
         SQL = SQL + " Empresa = '" + TxtCodigo + "', "
         SQL = SQL + " Data = " + MSqlDat(TxtData) + ", "
         SQL = SQL + " Fantasia = '" + TblCadEmpresa("Fantasia") + "'"
         AbreTabela.SqlSELECT (SQL)
         Set TblCadEmpresa = Nothing
         '************************************************************************************************************************
         SQL = " DELETE " + "T" + UsuarioCodigo + "_WORKEMPREL"
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         SQL = " SELECT * FROM CadEmpresa ORDER BY Codigo"
         Set TblCons = AbreTabela.SqlSELECT(SQL)
         TblCons.MoveFirst
         While Not (TblCons.EOF)
             SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpRel(Empresa,Nome,Fantasia,Data)"
             SQL = SQL + " VALUES ("
             SQL = SQL + MSqlStr(TblCons("Codigo")) + ", "
             SQL = SQL + MSqlStr(TblCons("Nome")) + ", "
             SQL = SQL + MSqlStr(TblCons("Fantasia")) + ", "
             MascTip = "##/##/####": MascCpo = TxtData: Mascara
             SQL = SQL + MascRetSql + ") "
             AbreTabela.SqlSELECT (SQL)
             TblCons.MoveNext
         Wend
         Set TblCons = Nothing
         GoTo 100
     End If
     '****************************************************************************************************************************
    SQL = " SELECT Codigo FROM CadEmpresa "
    SQL = SQL + " WHERE Codigo > = " + MSqlStr("01")
'vai tirar para todos os clientes essa empresa 51 ? Darlan sim para todos os clientes




' SQL = SQL + " AND   Codigo <> " + MSqlStr("51")
' 20/06/2023
'#256521 - Codificação Finalizada - Versão :   20/06/2023 11:53:02
' Mialich cadastrou uma empresa no código 51
' 11:49
' Posso liberar a seleçãp da empresa 51 ?
' Simus-Darlan, 11:49
' Sim
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        TxtCodigo.AddItem (TblCons("Codigo"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
     '****************************************************************************************************************************
100
     '****************************************************************************************************************************
     Me.Height = 3600
     Me.Width = 5200
     Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
     SQL = " SELECT * FROM " + "T" + UsuarioCodigo + "_WorkEmp"
     Set TblWorkEmp = AbreTabela.SqlSELECT(SQL)
     If MVal(TblWorkEmp("Empresa")) <= 50 Or IntegracaoTerceiros = True Then
         TxtCodigo = MNull(TblWorkEmp("Empresa"))
         SQLEmpresa = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
         Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
         If Not (TblCadEmpresa.EOF) Then
             LblFantasia.Caption = TblWorkEmp("Fantasia")
         End If
         Set TblCadEmpresa = Nothing
     End If
     If UCase(ServicoOracle) = UCase("GERENCIA") Then TxtCodigo = "": LblFantasia = ""
     '****************************************************************************************************************************
     SQL = " SELECT Senha FROM MnuSenha WHERE Sistema = " + MSqlStr(UCase("Empresa")) + " AND   Formulario = " + MSqlStr(UCase("SELECAO"))
     Set TblSenhaCons = AbreTabela.SqlSELECT(SQL)
     If Not (TblSenhaCons.EOF) Then
         Senha = CriptOut(TblSenhaCons("Senha"))
     Else
         Senha = ""
     End If
     Set TblSenhaCons = Nothing
     Me.Show: DoEvents
     If Left(ServicoOracle, 4) = "Loja" Then
         TxtCodigo = Mid(ServicoOracle, 5, 2)
         TxtCodigo.Enabled = False
     End If
     EmpresaAnterior = TxtCodigo
     TxtSenha.SetFocus
End Sub
Private Sub LblHoje_Click()
    TxtData = Right(LblHoje, 10)
    Calendario.Value = TxtData
End Sub
Private Sub TxtCodigo_LostFocus()
'     'vai tirar para todos os clientes essa empresa 51 ?
'    If TxtCodigo = "51" Then
'       TxtCodigo = "01"
'       TxtCodigo.SetFocus
'       Exit Sub
'    End If
       
    If Val(EmpresaFixa) <> 0 Then
        If Not (Val(TxtCodigo) = Val(EmpresaFixa) Or MVal(TxtCodigo) = Val(EmpresaFixa) + 50) Then
            TxtCodigo = EmpresaFixa
            SQLEmpresa = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
            If Not (TblCadEmpresa.EOF) Then
                LblFantasia.Caption = TblWorkEmp("Fantasia")
            End If
            Set TblCadEmpresa = Nothing
        End If
    End If
    '****************************************************************************************************************************
End Sub
Private Sub TxtSenha_GotFocus()
    TxtSenha.SelStart = 0
    TxtSenha.SelLength = Len(TxtSenha)
End Sub
Private Sub TxtSenha_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then Unload Me: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub
Private Sub TxtSenha_LostFocus()
    If TxtSenha = "" Then Exit Sub
    If TxtSenha <> Senha Then
        TxtCodigo.Clear
        '****************************************************************************************************************************
        SQL = " SELECT Codigo FROM CadEmpresa "
        SQL = SQL + " WHERE Codigo > = " + MSqlStr("01")
        'vai tirar para todos os clientes essa empresa 51 ? Darlan sim para todos os clientes
        
        
        
        
      ' SQL = SQL + " AND   Codigo <> " + MSqlStr("51")
      ' 20/06/2023
      '#256521 - Codificação Finalizada - Versão :   20/06/2023 11:53:02
      ' Mialich cadastrou uma empresa no código 51
      ' 11:49
      ' Posso liberar a seleçãp da empresa 51 ?
      ' Simus-Darlan, 11:49
      ' Sim
        
        
        SQL = SQL + " ORDER BY Codigo"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            TxtCodigo.AddItem (TblCons("Codigo"))
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
         '****************************************************************************************************************************
    Else
        TxtCodigo.Clear
        '****************************************************************************************************************************
        SQL = " SELECT Codigo FROM CadEmpresa "
        SQL = SQL + " WHERE Codigo > = " + MSqlStr("01")
'vai tirar para todos os clientes essa empresa 51 ? Darlan sim para todos os clientes




' SQL = SQL + " AND   Codigo <> " + MSqlStr("51")
' 20/06/2023
'#256521 - Codificação Finalizada - Versão :   20/06/2023 11:53:02
' Mialich cadastrou uma empresa no código 51
' 11:49
' Posso liberar a seleçãp da empresa 51 ?
' Simus-Darlan, 11:49
' Sim
        SQL = SQL + " ORDER BY Codigo"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            TxtCodigo.AddItem (TblCons("Codigo"))
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
        '****************************************************************************************************************************
    End If
End Sub
Private Sub TxtCodigo_Click()
    SQLEmpresa = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadEmpresa = AbreTabela.SqlSELECT(SQLEmpresa)
    If Not (TblCadEmpresa.EOF) Then
        LblFantasia.Caption = TblCadEmpresa("Fantasia")
        EmpresaAnterior = TxtCodigo
    End If
    Set TblCadEmpresa = Nothing
End Sub
Private Sub TxtCodigo_GotFocus()
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        MascTip = "##": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
        If MVal(TxtCodigo) = 0 Then Unload Me: Exit Sub
        If (Val(TxtCodigo) > 50 And TxtSenha <> Senha) Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCodigo = EmpresaAnterior
            If Trim(TxtCodigo) = "" Then TxtCodigo = "01"
            SQLEmpresa = " SELECT Fantasia FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblCadEmpresa = AbreTabela.SqlSELECT(SQLEmpresa)
            SQL = "UPDATE " + "T" + UsuarioCodigo + "_WorkEmp SET "
            SQL = SQL + " Empresa = '" + TxtCodigo + "', "
            SQL = SQL + " Data = " + MSqlDat(TxtData) + ", "
            SQL = SQL + " Fantasia = '" + TblCadEmpresa("Fantasia") + "'"
            AbreTabela.SqlSELECT (SQL)
            LblFantasia = TblCadEmpresa("Fantasia")
            Set TblCadEmpresa = Nothing
            TxtCodigo.SetFocus
            Exit Sub
        End If
        SQLEmpresa = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
        Set TblCadEmpresa = AbreTabela.SqlSELECT(SQLEmpresa)
        If TblCadEmpresa.EOF Then
          MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCodigo = EmpresaAnterior
            If Trim(TxtCodigo) = "" Then TxtCodigo = "01"
            SQLEmpresa = " SELECT Fantasia FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblCadEmpresa = AbreTabela.SqlSELECT(SQLEmpresa)
            SQL = "UPDATE " + "T" + UsuarioCodigo + "_WorkEmp SET "
            SQL = SQL + " Empresa = '" + TxtCodigo + "', "
            SQL = SQL + " Data = " + MSqlDat(TxtData) + ", "
            SQL = SQL + " Fantasia = '" + TblCadEmpresa("Fantasia") + "'"
            AbreTabela.SqlSELECT (SQL)
            LblFantasia = TblCadEmpresa("Fantasia")
            Set TblCadEmpresa = Nothing
            TxtCodigo.SetFocus
            Exit Sub
        Else
            LblFantasia.Caption = TblCadEmpresa("Fantasia")
            EmpresaAnterior = TxtCodigo
        End If
        Sendkeys "{TAB}"
    End If
    If KeyAscii = 27 Then Unload Me
End Sub
Private Sub TxtData_GotFocus()
    TxtData.SelStart = 0
    TxtData.SelLength = Len(TxtData)
End Sub
Private Sub TxtData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtData_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtCodigo = "" Then Exit Sub
        If TxtData = "" Then Exit Sub
        CmdOk.SetFocus
    End If
    If KeyAscii = 27 Then Unload MDIForm1: Main
End Sub
Private Sub CmdOk_Click()
    If TxtCodigo = "" Then Exit Sub
    If IntegracaoTerceiros = False Then
        If TxtCodigo > "50" And TxtSenha = "" Then
            TxtCodigo = ""
            LblFantasia = ""
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
    MascTip = "##/##/####": MascCpo = TxtData: Mascara: TxtData = MascRet
    MDat = "31"
    If Mid(MascRet, 4, 2) < "01" Or Mid(MascRet, 4, 2) > "12" Then
        MsgBox "Data Invalida", vbExclamation, "Atenção !!!"
        TxtData = Format(Date, "DD/MM/YYYY")
        TxtData.SetFocus
        TxtData.SelStart = 0
        TxtData.SelLength = Len(TxtData)
        Exit Sub
    End If
    If Mid(MascRet, 4, 2) = "04" Or Mid(MascRet, 4, 2) = "06" Or Mid(MascRet, 4, 2) = "07" Or Mid(MascRet, 4, 2) = "09" Or Mid(MascRet, 4, 2) = "11" Then MDat = "30"
    If Mid(MascRet, 4, 2) = "02" Then
        If (Val(Mid(MascRet, 5)) / 4) - Fix((Val(Mid(MascRet, 5)) / 4)) = 0 Then
            MDat = "29"
        Else
            MDat = "28"
        End If
    End If
    If Mid(MascRet, 1, 2) < "01" Or Mid(MascRet, 3, 2) > MDat Then
        MsgBox "Data Invalida", vbExclamation, "Atenção !!!"
        TxtData = Format(Date, "DD/MM/YYYY")
        TxtData.SetFocus
        TxtData.SelStart = 0
        TxtData.SelLength = Len(TxtData)
        Exit Sub
    End If
    If Right(MascRet, 2) > Right(Format(Date, "DDMMYY"), 2) Then
        MsgBox "       Data Invalida" + Chr(13) + "Diferente do Ano Corrente", vbExclamation, "Atenção !!!"
    End If
    If IsDate(MascRet) = False Then
        MsgBox "Data Invalida", vbExclamation, "Atenção !!!"
        TxtData = Format(Date, "DD/MM/YYYY")
        TxtData.SetFocus
        TxtData.SelStart = 0
        TxtData.SelLength = Len(TxtData)
        Exit Sub
    End If
    If DataInvCob = True Then
        TxtData = Mid(Date, 1, 2) + Mid(Date, 4, 2) + Right(Date, 2)
        DataInvCob = False
        TxtData = Mid(Date, 1, 2) + Mid(Date, 4, 2) + Right(Date, 2)
        TxtData.SelStart = 0
        TxtData.SelLength = Len(TxtData)
        TxtData.SetFocus
        Exit Sub
    End If
    SQLEmpresa = " SELECT Fantasia FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadEmpresa = AbreTabela.SqlSELECT(SQLEmpresa)
    '****************************************************************************************************************************
    SQL = "UPDATE WorkEmp SET "
    SQL = SQL + " Empresa = '" + TxtCodigo + "', "
    SQL = SQL + " Data = " + MSqlDat(TxtData) + ", "
    SQL = SQL + " Fantasia = '" + TblCadEmpresa("Fantasia") + "'"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_WorkEmp SET "
    SQL = SQL + " Empresa = '" + TxtCodigo + "', "
    SQL = SQL + " Data = " + MSqlDat(TxtData) + ", "
    SQL = SQL + " Fantasia = '" + TblCadEmpresa("Fantasia") + "'"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Set TblCadEmpresa = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE " + "T" + UsuarioCodigo + "_WORKEMPREL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadEmpresa ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpRel(Empresa,Nome,Fantasia,Data)"
        SQL = SQL + " VALUES ("
        SQL = SQL + MSqlStr(TblCons("Codigo")) + ", "
        SQL = SQL + MSqlStr(TblCons("Nome")) + ", "
        SQL = SQL + MSqlStr(TblCons("Fantasia")) + ", "
        MascTip = "##/##/####": MascCpo = TxtData: Mascara
        SQL = SQL + MascRetSql + ") "
        AbreTabela.SqlSELECT (SQL)
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
     If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
       SQL = " SELECT * FROM MnuVinculo"
       SQL = SQL + " WHERE Programa IN(" + MSqlStr(UCase("CafBens"))
       SQL = SQL + MSqlStr(UCase("CafBens")) + ","
       SQL = SQL + MSqlStr(UCase("PcpOperTxPed")) + ")"
       SQL = SQL + " AND   Usuario = " + MSqlStr(UsuarioOracle)
       Set TblCons = AbreTabela.SqlSELECT(SQL)
       If Not (TblCons.EOF) Then
            SQL = " SELECT Ajustado FROM VendaStatus WHERE ROWNUM = 1 "
            Set TblStatus = AbreTabela.SqlSELECT(SQL)
            StatusOk = False: If IsNull(TblStatus("Ajustado")) Then StatusOk = True
            If StatusOk = False Then
               If CDate(TblStatus("Ajustado")) <> CDate(TxtData) Then StatusOk = True
            End If
            If StatusOk = True Then
                Me.Hide
                On Error GoTo 1000
                Transfer = "APENAS CALCULO"
                FrmVendaStatus.Show
             End If
            Set TblStatus = Nothing
       End If
       Set TblCons = Nothing
    End If
1000
    '****************************************************************************************************************************
    SQL = " SELECT * FROM " + "T" + UsuarioCodigo + "_WorkEmp"
    Set TblWorkEmp = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Unload Me
End Sub
Private Sub TxtData_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtData: Mascara: TxtData = MascRet
    On Error GoTo 1000
    Calendario.Value = CDate(TxtData)
    If DataInvCob = True Then
        TxtData = Mid(Date, 1, 2) + Mid(Date, 4, 2) + Right(Date, 2)
        TxtData.SelStart = 0
        TxtData.SelLength = Len(TxtData)
        DataInvCob = False
        TxtData.SetFocus
    End If
    Exit Sub
1000
    TxtData.SetFocus
End Sub
Private Sub Calendario_SelChange(ByVal StartDate As Date, ByVal EndDate As Date, Cancel As Boolean)
    TxtData = Format(Calendario.Value, "DD/MM/YYYY")
    MDIForm1.StatusBar1.Panels(3) = CStr(TblWorkEmp("Empresa")) + " - " + TblWorkEmp("Fantasia") + " - " + CStr(Format(TxtData, "DD/MM/YY"))
    MDIForm1.LblData = CStr(Format(TxtData, "DD/MM/YY"))
    If DataInvCob = True Then
        TxtData = Mid(Date, 1, 2) + Mid(Date, 4, 2) + Right(Date, 2)
        TxtData.SelStart = 0
        TxtData.SelLength = Len(TxtData)
        DataInvCob = False
    End If
    CmdOk.SetFocus
End Sub
Private Sub TesteData()
    Exit Sub
    If CDate(TxtData) < CDate(Date) Then
        Ms = Chr(13) + Chr(13) + Chr(13)
        Ms = Ms + "               -------------------------------------------------------------------                 " + Chr(13)
        Ms = Ms + "                                 DATA SELECIONADA" + Chr(13)
        Ms = Ms + "                                       " + TxtData + Chr(13) + Chr(13)
        Ms = Ms + "                               Verifique a Data , pois é " + Chr(13)
        Ms = Ms + "                          INFERIOR a de Hoje (" + CStr(Format(Date, "DD/MM/YYYY")) + ")" + Chr(13)
        Ms = Ms + "               -------------------------------------------------------------------                 " + Chr(13)
        Ms = Ms + Chr(13) + Chr(13) + Chr(13)
        MsgBox Ms, vbExclamation, "Atenção !!!"
    End If
    If CDate(TxtData) > CDate(Date) Then
        Ms = Chr(13) + Chr(13) + Chr(13)
        Ms = Ms + "               -------------------------------------------------------------------                 " + Chr(13)
        Ms = Ms + "                                 DATA SELECIONADA" + Chr(13)
        Ms = Ms + "                                       " + TxtData + Chr(13) + Chr(13)
        Ms = Ms + "                               Verifique a Data , pois é " + Chr(13)
        Ms = Ms + "                          SUPERIOR a de Hoje (" + CStr(Format(Date, "DD/MM/YYYY")) + ")" + Chr(13)
        Ms = Ms + "               -------------------------------------------------------------------                 " + Chr(13)
        Ms = Ms + Chr(13) + Chr(13) + Chr(13)
        MsgBox Ms, vbExclamation, "Atenção !!!"
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ControlFormOk = False
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    TesteData
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT * FROM " + "T" + UsuarioCodigo + "_WorkEmp"
    Set TblWorkEmp = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQLEmpresa = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadEmpresa = AbreTabela.SqlSELECT(SQLEmpresa)
    MDIForm1.StatusBar1.Panels(3) = CStr(TblWorkEmp("Empresa")) + " - " + TblWorkEmp("Fantasia") + " - " + CStr(TblWorkEmp("Data"))
    On Error Resume Next
    MDIForm1.LblData = CStr(Format(TblWorkEmp("Data"), "DD/MM/YY"))
    '****************************************************************************************************************************
    Arq = "C:\Integrado\Servico\Servico.Ora"
    If Not (ArquivExiste(Arq)) Then Arq = "F:\Integrado\Servico\Servico.Ora"
    Open Arq For Input As #100
    Line Input #100, WW: ConexaoOracle = WW
    Line Input #100, WW
    Line Input #100, WW
    Line Input #100, WW
    Line Input #100, WW
    Line Input #100, WW
    Line Input #100, WW
    Line Input #100, WW
    ServicoLoja = UCase(Trim(WW))
    ServicoLoja = ServicoLoja + TxtCodigo
    Close 100
    '****************************************************************************************************************************
    If TblCadEmpresa("Tipo") = "I" Then TipoOracle = "INDUSTRIA"
    If TblCadEmpresa("Tipo") = "C" Then TipoOracle = "COMERCIO"
    If TblCadEmpresa("Tipo") = "V" Then TipoOracle = "VAREJO"
    If TblCadEmpresa("Tipo") = "T" Then TipoOracle = "TRANSFORMACAO"
    '****************************************************************************************************************************
    '******************************************************************************************************************
    SQL = " SELECT * FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblConsTipoEmpresa = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsTipoEmpresa.EOF) Then
      TipoEmpresa = TblConsTipoEmpresa("Tipo")
    End If
    Set TblConsTipoEmpresa = Nothing
    '******************************************************************************************************************
    ServerOk = ""
    '******************************************************************************************************************
    FuncoesPlSqlBibl000.PropWorkEmpEmpresa = TblWorkEmp("Empresa")
    FuncoesPlSqlBibl000.PropWorkempData = TblWorkEmp("Data")
End Sub

