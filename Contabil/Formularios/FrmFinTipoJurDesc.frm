VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmFinTipoJurDesc 
   Caption         =   "Cadastro de Tipos Juros, Multas e Descontos"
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
   Icon            =   "FrmFinTipoJurDesc.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.TextBox TxtReceberMulta 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   2220
      MaxLength       =   3
      TabIndex        =   18
      Top             =   3530
      Width           =   580
   End
   Begin VB.TextBox TxtPagarMulta 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   2220
      MaxLength       =   3
      TabIndex        =   16
      Top             =   3200
      Width           =   580
   End
   Begin VB.Frame Frame1 
      Height          =   5895
      Left            =   60
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.TextBox TxtPagarjuros 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2160
         MaxLength       =   3
         TabIndex        =   2
         Top             =   1560
         Width           =   580
      End
      Begin VB.TextBox TxtPagardesconto 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2160
         MaxLength       =   3
         TabIndex        =   4
         Top             =   1860
         Width           =   580
      End
      Begin VB.TextBox TxtReceberjuros 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2160
         MaxLength       =   3
         TabIndex        =   7
         Top             =   2160
         Width           =   580
      End
      Begin VB.TextBox TxtReceberdesconto 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2160
         MaxLength       =   3
         TabIndex        =   10
         Top             =   2460
         Width           =   580
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   90
         TabIndex        =   12
         Top             =   5100
         Width           =   11115
         _Version        =   65536
         _ExtentX        =   19288
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10620
         Top             =   3840
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   10740
         Top             =   120
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   8
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinTipoJurDesc.frx":030A
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinTipoJurDesc.frx":0626
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinTipoJurDesc.frx":0942
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinTipoJurDesc.frx":0C5E
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinTipoJurDesc.frx":153A
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinTipoJurDesc.frx":1856
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinTipoJurDesc.frx":1CAA
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinTipoJurDesc.frx":20FE
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label LblReceberMultaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2750
         TabIndex        =   20
         Top             =   3110
         Width           =   5895
      End
      Begin VB.Label LblPagarMultaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2750
         TabIndex        =   19
         Top             =   2760
         Width           =   5895
      End
      Begin VB.Label LblReceberdescontoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2750
         TabIndex        =   11
         Top             =   2460
         Width           =   5895
      End
      Begin VB.Label LblReceberMulta 
         Caption         =   "&Multas Recebidas:"
         Height          =   210
         Left            =   270
         TabIndex        =   17
         Top             =   3050
         Width           =   1635
      End
      Begin VB.Label LblPagarMulta 
         Caption         =   "P&agamento de Multa:"
         Height          =   210
         Left            =   270
         TabIndex        =   15
         Top             =   2760
         Width           =   1635
      End
      Begin VB.Label LblPagarJurosDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2750
         TabIndex        =   14
         Top             =   1560
         Width           =   5895
      End
      Begin VB.Label LblPagarjuros 
         AutoSize        =   -1  'True
         Caption         =   "&Pagamento de Juros :"
         Height          =   210
         Left            =   270
         TabIndex        =   1
         Top             =   1560
         Width           =   1560
      End
      Begin VB.Label LblPagardesconto 
         AutoSize        =   -1  'True
         Caption         =   "&Desconto Obtidos:"
         Height          =   210
         Left            =   270
         TabIndex        =   3
         Top             =   1860
         Width           =   1335
      End
      Begin VB.Label LblPagardescontoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2750
         TabIndex        =   5
         Top             =   1860
         Width           =   5895
      End
      Begin VB.Label LblReceberjuros 
         AutoSize        =   -1  'True
         Caption         =   "&Juros Recebidos:"
         Height          =   210
         Left            =   270
         TabIndex        =   6
         Top             =   2160
         Width           =   1260
      End
      Begin VB.Label LblReceberjurosDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2750
         TabIndex        =   8
         Top             =   2160
         Width           =   5895
      End
      Begin VB.Label LblReceberdesconto 
         AutoSize        =   -1  'True
         Caption         =   "&Desconto Concedidos:"
         Height          =   210
         Left            =   270
         TabIndex        =   9
         Top             =   2460
         Width           =   1635
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   13
      Top             =   0
      Width           =   11475
      _ExtentX        =   20241
      _ExtentY        =   635
      ButtonWidth     =   609
      ButtonHeight    =   582
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImlOpcoes"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdAlterar"
            Object.ToolTipText     =   "Alterar"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmFinTipoJurDesc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim Opcao As String
Dim TblFinTipoJurDesc As Recordset
Dim TblFinTipoJurDescAux As Recordset
Dim Pagarjuros As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
    Me.Hide
    Msg = MsgBox("Deseja limpar a tabela e carregar os tipos de movimentos novamente ???", vbExclamation + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        SQL = " DELETE FinTipoJurDesc "
        AbreTabela.SqlSELECT (SQL)
    End If
    SQL = " SELECT * FROM FinTipoJurDesc "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        SQL = " INSERT INTO FinTipoJurDesc (Pagarjuros,Pagardesconto,Receberjuros,Receberdesconto,PagarMulta,ReceberMulta)"
        SQL = SQL + " VALUES ('000','000','000','000','000','000')"
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    Opcao = "A"
    Desativa_Botao
    Gravar.Caption = "&Alterar"
    Gravar.Enabled = False
    Ativa_Campos
    Limpa_Campos
    Ler_Tabela
    Me.Show
    DoEvents
    TxtPagarjuros.SetFocus
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1).Text = "Cadastro de Tipos Juros e Descontos"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1).Text = "Cadastro de Tipos Juros e Descontos"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    Opcao = ""
    MensStatusBar ""
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    Gravar.Caption = ""
    Gravar.Visible = True
    Gravar.Enabled = False
    Gravar.Enabled = False
    Limpa_Campos
    Desativa_Campos
End Sub
Private Sub Desativa_Botao()
    TlbOpcoes.Buttons(1).Enabled = False
    TlbOpcoes.Buttons(2).Enabled = False
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtPagarjuros.Enabled = True
    TxtPagardesconto.Enabled = True
    TxtReceberjuros.Enabled = True
    TxtReceberdesconto.Enabled = True
    TxtPagarMulta.Enabled = True
    TxtReceberdesconto.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtPagarjuros.Enabled = False
    TxtPagardesconto.Enabled = False
    TxtReceberjuros.Enabled = False
    TxtReceberdesconto.Enabled = False
    TxtPagarMulta.Enabled = False
    TxtReceberdesconto.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = " SELECT * FROM FinTipoJurDesc "
    Set TblFinTipoJurDescAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblFinTipoJurDescAux("Pagarjuros"))) Then TxtPagarjuros.Text = TblFinTipoJurDescAux("Pagarjuros") Else TxtPagarjuros.Text = ""
    If Not (IsNull(TblFinTipoJurDescAux("Pagardesconto"))) Then TxtPagardesconto.Text = TblFinTipoJurDescAux("Pagardesconto") Else TxtPagardesconto.Text = ""
    If Not (IsNull(TblFinTipoJurDescAux("Receberjuros"))) Then TxtReceberjuros.Text = TblFinTipoJurDescAux("Receberjuros") Else TxtReceberjuros.Text = ""
    If Not (IsNull(TblFinTipoJurDescAux("Receberdesconto"))) Then TxtReceberdesconto.Text = TblFinTipoJurDescAux("Receberdesconto") Else TxtReceberdesconto.Text = ""
    If Not (IsNull(TblFinTipoJurDescAux("PagarMulta"))) Then TxtPagarMulta.Text = TblFinTipoJurDescAux("PagarMulta") Else TxtPagarMulta.Text = ""
    If Not (IsNull(TblFinTipoJurDescAux("ReceberMulta"))) Then TxtReceberMulta.Text = TblFinTipoJurDescAux("ReceberMulta") Else TxtReceberMulta.Text = ""
    DescricaoPagarJuros
    DescricaoPagardesconto
    DescricaoReceberjuros
    DescricaoReceberdesconto
    DescricaoPagarMulta
    DescricaoReceberMulta
End Sub
Private Sub Gravar_Tabela()
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Pagarjuros": CpoTxt(NCpo) = TxtPagarjuros: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Pagardesconto": CpoTxt(NCpo) = TxtPagardesconto: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Receberjuros": CpoTxt(NCpo) = TxtReceberjuros: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Receberdesconto": CpoTxt(NCpo) = TxtReceberdesconto: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "PagarMulta": CpoTxt(NCpo) = TxtPagarMulta: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "ReceberMulta": CpoTxt(NCpo) = TxtReceberMulta: CpoMas(NCpo) = "###"
    SQL = "UPDATE FinTipoJurDesc SET " + Chr(13)
    For A = 1 To NCpo
        If Trim(CpoTxt(A)) <> "" Then
            If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                CpoDad = AspTip + MascRet + AspTip
            End If
            If Left(CpoMas(A), 1) = "A" Then
                CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                CpoDad = AspTip + Trim(CpoTxt(A)) + AspTip
            End If
            If CpoMas(A) = "##/##/####" Then
                MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                CpoDad = MascRetSql
            End If
            If A <> NCpo Then
                SQL = SQL + Cpo(A) + " = " + CpoDad + " ," + Chr(13)
            Else
                SQL = SQL + Cpo(A) + " = " + CpoDad
            End If
        Else
            If A <> NCpo Then
                SQL = SQL + Cpo(A) + " = NULL , " + Chr(13)
            Else
                SQL = SQL + Cpo(A) + " = NULL"
            End If
        End If
    Next A
    AbreTabela.SqlSELECT (SQL)
    Screen.MousePointer = 0
    Ativa_Botao
End Sub
Private Sub Limpa_Campos()
    TxtPagarjuros.Text = ""
    TxtPagardesconto.Text = ""
    TxtReceberjuros.Text = ""
    TxtReceberdesconto.Text = ""
    TxtPagarMulta.Text = ""
    TxtReceberMulta.Text = ""
    LblPagarJurosDescricao.Caption = ""
    LblPagardescontoDescricao.Caption = ""
    LblReceberjurosDescricao.Caption = ""
    LblReceberdescontoDescricao.Caption = ""
    LblPagarMultaDescricao.Caption = ""
    LblReceberMultaDescricao.Caption = ""
    FocoPoint = False
    TxtPagarjuros.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtPagarjuros.Text = "" Then TxtPagarjuros.SetFocus: Exit Sub
    If TxtPagardesconto.Text = "" Then TxtPagardesconto.SetFocus: Exit Sub
    If TxtReceberjuros.Text = "" Then TxtReceberjuros.SetFocus: Exit Sub
    If TxtReceberdesconto.Text = "" Then TxtReceberdesconto.SetFocus: Exit Sub
    If TxtPagarMulta.Text = "" Then TxtPagarMulta.SetFocus: Exit Sub
    If TxtReceberMulta.Text = "" Then TxtPagarMulta.SetFocus: Exit Sub
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        Ler_Tabela
        TxtPagarjuros.SetFocus
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub Gravar_Click()
    Gravar_Tabela
    Limpa_Campos
    Gravar.Enabled = False
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtPagarJuros_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtPagarjuros.SelStart = 0
    TxtPagarjuros.SelLength = Len(TxtPagarjuros.Text)
    TxtPagarjuros.BackColor = &H80000016
End Sub
Private Sub TxtPagarJuros_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtPagarjuros.Text = ""
        FocoPoint = True
        Set Foco = Me.TxtPagarjuros
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPagarJuros_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPagarJuros_LostFocus()
    TxtPagarjuros.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtPagarjuros.Text) <> 0 Then
        MascTip = "###": MascCpo = TxtPagarjuros.Text: Mascara: TxtPagarjuros.Text = MascRet
        DescricaoPagarJuros
    End If
End Sub
Private Sub DescricaoPagarJuros()
    On Error Resume Next
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtPagarjuros.Text + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblPagarJurosDescricao.Caption = TblCons("Nome")
    Else
        LblPagarJurosDescricao.Caption = ""
        If TxtPagarjuros.Text <> "" Then
            MsgBox "PagarJuros Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtPagarjuros.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtPagardesconto_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtPagardesconto.SelStart = 0
    TxtPagardesconto.SelLength = Len(TxtPagardesconto.Text)
    TxtPagardesconto.BackColor = &H80000016
End Sub
Private Sub TxtPagardesconto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtPagardesconto.Text = ""
        FocoPoint = True
        Set Foco = Me.TxtPagardesconto
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPagardesconto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPagardesconto_LostFocus()
    TxtPagardesconto.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtPagardesconto.Text) <> 0 Then
        MascTip = "###": MascCpo = TxtPagardesconto.Text: Mascara: TxtPagardesconto.Text = MascRet
        DescricaoPagardesconto
    End If
End Sub
Private Sub DescricaoPagardesconto()
    On Error Resume Next
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtPagardesconto.Text + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblPagardescontoDescricao.Caption = TblCons("Nome")
    Else
        LblPagardescontoDescricao.Caption = ""
        If TxtPagardesconto.Text <> "" Then
            MsgBox "Pagardesconto Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtPagardesconto.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtPagarMulta_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtPagarMulta.SelStart = 0
    TxtPagarMulta.SelLength = Len(TxtPagarMulta.Text)
    TxtPagarMulta.BackColor = &H80000016
End Sub
Private Sub TxtPagarMulta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtPagarjuros.Text = ""
        FocoPoint = True
        Set Foco = Me.TxtPagarMulta
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPagarMulta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPagarMulta_LostFocus()
    TxtPagarMulta.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtPagarMulta.Text) <> 0 Then
        MascTip = "###": MascCpo = TxtPagarMulta.Text: Mascara: TxtPagarMulta.Text = MascRet
        DescricaoPagarMulta
    End If
End Sub
Private Sub DescricaoPagarMulta()
    On Error Resume Next
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtPagarMulta.Text + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblPagarMultaDescricao.Caption = TblCons("Nome")
    Else
        LblPagarMultaDescricao.Caption = ""
        If TxtPagarMulta.Text <> "" Then
            MsgBox "PagarMulta Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtPagarMulta.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtReceberjuros_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtReceberjuros.SelStart = 0
    TxtReceberjuros.SelLength = Len(TxtReceberjuros.Text)
    TxtReceberjuros.BackColor = &H80000016
End Sub
Private Sub TxtReceberjuros_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtReceberjuros.Text = ""
        FocoPoint = True
        Set Foco = Me.TxtReceberjuros
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtReceberjuros_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtReceberjuros_LostFocus()
    TxtReceberjuros.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtReceberjuros.Text) <> 0 Then
        MascTip = "###": MascCpo = TxtReceberjuros.Text: Mascara: TxtReceberjuros.Text = MascRet
        DescricaoReceberjuros
    End If
End Sub
Private Sub DescricaoReceberjuros()
    On Error Resume Next
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtReceberjuros.Text + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblReceberjurosDescricao.Caption = TblCons("Nome")
    Else
        LblReceberjurosDescricao.Caption = ""
        If TxtReceberjuros.Text <> "" Then
            MsgBox "Receberjuros Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtReceberjuros.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtReceberdesconto_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtReceberdesconto.SelStart = 0
    TxtReceberdesconto.SelLength = Len(TxtReceberdesconto.Text)
    TxtReceberdesconto.BackColor = &H80000016
End Sub
Private Sub TxtReceberdesconto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtReceberdesconto.Text = ""
        FocoPoint = True
        Set Foco = Me.TxtReceberdesconto
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtReceberdesconto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtReceberdesconto_LostFocus()
    TxtReceberdesconto.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtReceberdesconto.Text) <> 0 Then
        MascTip = "###": MascCpo = TxtReceberdesconto.Text: Mascara: TxtReceberdesconto.Text = MascRet
        DescricaoReceberdesconto
    End If
End Sub
Private Sub DescricaoReceberdesconto()
    On Error Resume Next
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtReceberdesconto.Text + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblReceberdescontoDescricao.Caption = TblCons("Nome")
    Else
        LblReceberdescontoDescricao.Caption = ""
        If TxtReceberdesconto.Text <> "" Then
            MsgBox "Receberdesconto Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtReceberdesconto.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
Private Sub TxtReceberMulta_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtReceberMulta.SelStart = 0
    TxtReceberMulta.SelLength = Len(TxtReceberMulta.Text)
    TxtReceberMulta.BackColor = &H80000016
End Sub
Private Sub TxtReceberMulta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtPagarjuros.Text = ""
        FocoPoint = True
        Set Foco = Me.TxtReceberMulta
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtReceberMulta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtReceberMulta_LostFocus()
    TxtReceberMulta.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtReceberMulta.Text) <> 0 Then
        MascTip = "###": MascCpo = TxtReceberMulta.Text: Mascara: TxtReceberMulta.Text = MascRet
        DescricaoReceberMulta
    End If
End Sub
Private Sub DescricaoReceberMulta()
    On Error Resume Next
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtReceberMulta.Text + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblReceberMultaDescricao.Caption = TblCons("Nome")
    Else
        LblReceberMultaDescricao.Caption = ""
        If TxtReceberMulta.Text <> "" Then
            MsgBox "ReceberMulta Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtReceberMulta.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
