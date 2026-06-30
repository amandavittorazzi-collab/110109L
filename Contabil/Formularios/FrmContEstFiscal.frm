VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form FrmContEstFiscal 
   Caption         =   "Cadastro de Vinculos para Contas do Estoque Fiscal"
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
   Icon            =   "FrmContEstFiscal.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6255
      Left            =   90
      TabIndex        =   0
      Top             =   60
      Width           =   11355
      Begin VB.TextBox TxtDebite 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Microsoft Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2445
         MaxLength       =   7
         TabIndex        =   5
         Top             =   2490
         Width           =   840
      End
      Begin VB.TextBox TxtCredite 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Microsoft Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2445
         MaxLength       =   7
         TabIndex        =   8
         Top             =   2790
         Width           =   840
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2415
         Locked          =   -1  'True
         MaxLength       =   2
         TabIndex        =   2
         Top             =   1680
         Width           =   420
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   90
         TabIndex        =   10
         Top             =   5430
         Width           =   11115
         _Version        =   65536
         _ExtentX        =   19288
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&Debite-Custo da Mercadoria :"
         Height          =   210
         Left            =   240
         TabIndex        =   4
         Top             =   2520
         Width           =   2100
      End
      Begin VB.Label LblDebiteDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   3285
         TabIndex        =   6
         Top             =   2490
         Width           =   5505
      End
      Begin VB.Label LblCrediteDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   3285
         TabIndex        =   9
         Top             =   2790
         Width           =   5505
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "&Credite-Estoque:"
         Height          =   210
         Left            =   255
         TabIndex        =   7
         Top             =   2820
         Width           =   1200
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   255
         TabIndex        =   1
         Top             =   1650
         Width           =   720
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2850
         TabIndex        =   3
         Top             =   1680
         Width           =   5940
      End
   End
End
Attribute VB_Name = "FrmContEstFiscal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblContEstFiscal As Recordset
Dim TblContEstFiscalAux As Recordset
Dim Evento As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM ContEstFiscal WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) = 0 Then
        SQL = "INSERT INTO ContEstFiscal (Empresa,Debite,Credite) Values (" + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ",'00000-0','00000-0')"
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    
    Me.Show
    DoEvents
    Ler_Tabela
    TxtEmpresa.SetFocus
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
Private Sub Ler_Tabela()
    SQL = "SELECT * FROM ContEstFiscal WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblContEstFiscalAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblContEstFiscalAux("Empresa"))) Then TxtEmpresa = Trim(TblContEstFiscalAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblContEstFiscalAux("Debite"))) Then TxtDebite = Trim(TblContEstFiscalAux("Debite")) Else TxtDebite = ""
    If Not (IsNull(TblContEstFiscalAux("Credite"))) Then TxtCredite = Trim(TblContEstFiscalAux("Credite")) Else TxtCredite = ""
    DescricaoEmpresa
    DescricaoDebite
    DescricaoCredite
End Sub
Private Sub Gravar_Tabela()
    SQL = "UPDATE ContEstFiscal SET " + Chr(13)
    SQL = SQL + " Credite = " + MSqlStr(TxtCredite) + ","
    SQL = SQL + " Debite = " + MSqlStr(TxtDebite) + " "
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub Gravar_Click()
    Gravar_Tabela
    Unload Me
End Sub
Private Sub TxtEmpresa_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtEmpresa.SelStart = 0
    TxtEmpresa.SelLength = Len(TxtEmpresa)
    TxtEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtEmpresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEmpresa = ""
        FocoPoint = True
        Set Foco = Me.TxtEmpresa
        FrmGridEmpresa.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmpresa_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmpresa_LostFocus()
    TxtEmpresa.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtEmpresa) <> 0 Then
        MascTip = "##": MascCpo = TxtEmpresa: Mascara: TxtEmpresa = MascRet
        DescricaoEmpresa
    End If
End Sub
Private Sub DescricaoEmpresa()
    If TxtEmpresa = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblEmpresaDescricao.Caption = TblCons("Nome")
    Else
        LblEmpresaDescricao.Caption = ""
        If TxtEmpresa <> "" Then
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção"
            TxtEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtDebite_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDebite.SelStart = 0
    TxtDebite.SelLength = Len(TxtDebite)
    TxtDebite.BackColor = &H80000016
End Sub
Private Sub TxtDebite_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDebite = ""
        FocoPoint = True
        Set Foco = Me.TxtDebite
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDebite_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDebite_LostFocus()
    TxtDebite.BackColor = &H80000005
    If TxtDebite = "" Then Exit Sub
    MensStatusBar ""
    If Len(TxtDebite) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtDebite: Mascara: TxtDebite = MascRet
        DescricaoDebite
    End If
End Sub
Private Sub DescricaoDebite()
    If TxtDebite = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Redutor = " + MSqlStr(TxtDebite)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblDebiteDescricao.Caption = MNull(TblCons("Classificacao")) + "  " + MNull(TblCons("Descricao"))
        If TblCons("Elementar") <> "E" Then
            MsgBox "Debite Não é Elementar", vbExclamation, "Atenção"
            TxtDebite.SetFocus
            Exit Sub
        End If
    Else
        LblDebiteDescricao.Caption = ""
        If TxtDebite <> "" Then
            MsgBox "Debite Não Cadastrado", vbExclamation, "Atenção"
            TxtDebite.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCredite_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCredite.SelStart = 0
    TxtCredite.SelLength = Len(TxtCredite)
    TxtCredite.BackColor = &H80000016
End Sub
Private Sub TxtCredite_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCredite = ""
        FocoPoint = True
        Set Foco = Me.TxtCredite
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCredite_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Gravar.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCredite_LostFocus()
    TxtCredite.BackColor = &H80000005
    If TxtCredite = "" Then Exit Sub
    MensStatusBar ""
    If Len(TxtCredite) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtCredite: Mascara: TxtCredite = MascRet
        DescricaoCredite
    End If
End Sub
Private Sub DescricaoCredite()
    If TxtCredite = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Redutor = " + MSqlStr(TxtCredite)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCrediteDescricao.Caption = MNull(TblCons("Classificacao")) + "  " + MNull(TblCons("Descricao"))
        If TblCons("Elementar") <> "E" Then
            MsgBox "Credite Não é Elementar", vbExclamation, "Atenção"
            TxtCredite.SetFocus
            Exit Sub
        End If
    Else
        LblCrediteDescricao.Caption = ""
        If TxtCredite <> "" Then
            MsgBox "Credite Não Cadastrado", vbExclamation, "Atenção"
            TxtCredite.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
