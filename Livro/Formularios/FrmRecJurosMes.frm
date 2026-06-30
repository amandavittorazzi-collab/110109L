VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmRecJurosMes 
   Caption         =   "Cadastro de Parametros de Juros e Descontos"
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
   Icon            =   "FrmRecJurosMes.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FrmPrincipal 
      Height          =   6285
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   11355
      Begin VB.TextBox TxtCampanha 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   6930
         TabIndex        =   3
         ToolTipText     =   "Informe o percentual máximo do bloqueio do VendaOrc"
         Top             =   1950
         Width           =   900
      End
      Begin VB.TextBox TxtJuros 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   6930
         TabIndex        =   5
         Top             =   2280
         Width           =   900
      End
      Begin VB.TextBox TxtJurosDv 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   6930
         TabIndex        =   7
         Top             =   2640
         Width           =   900
      End
      Begin VB.TextBox TxtCarencia 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   6930
         TabIndex        =   9
         Top             =   3000
         Width           =   900
      End
      Begin VB.TextBox TxtDesconto 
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
         ForeColor       =   &H00000080&
         Height          =   315
         Left            =   7530
         MaxLength       =   1
         TabIndex        =   11
         Top             =   3360
         Width           =   300
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   12
         Top             =   5550
         Width           =   11115
         _Version        =   65536
         _ExtentX        =   19288
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10830
         Top             =   5520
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
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   60
         Top             =   5370
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   9
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmRecJurosMes.frx":030A
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmRecJurosMes.frx":0626
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmRecJurosMes.frx":0942
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmRecJurosMes.frx":0C5E
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmRecJurosMes.frx":153A
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmRecJurosMes.frx":1856
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmRecJurosMes.frx":1CAA
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmRecJurosMes.frx":20FE
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmRecJurosMes.frx":241A
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "% Juros Descontos de Campanha :"
         Height          =   210
         Left            =   2700
         TabIndex        =   2
         Top             =   1950
         Width           =   2550
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Parametros de Juros e Descontos"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   3480
         TabIndex        =   1
         Top             =   900
         Width           =   3570
      End
      Begin VB.Label LblVista 
         AutoSize        =   -1  'True
         Caption         =   "% Juros Mensais Padrão :"
         Height          =   210
         Left            =   2700
         TabIndex        =   4
         Top             =   2280
         Width           =   1890
      End
      Begin VB.Label LblPrazo 
         AutoSize        =   -1  'True
         Caption         =   "% Juros Mensais Padrão (DV)"
         Height          =   210
         Left            =   2700
         TabIndex        =   6
         Top             =   2640
         Width           =   2190
      End
      Begin VB.Label LblVistafe 
         AutoSize        =   -1  'True
         Caption         =   "Dias de Carência para Início de Cobrança dos Juros :"
         Height          =   210
         Left            =   2700
         TabIndex        =   8
         Top             =   3000
         Width           =   3840
      End
      Begin VB.Label LblPrazofe 
         AutoSize        =   -1  'True
         Caption         =   "DARÁ DESCONTO PARA ANTECIPAÇÃO :"
         ForeColor       =   &H00000080&
         Height          =   210
         Left            =   2700
         TabIndex        =   10
         Top             =   3360
         Width           =   3045
      End
   End
End
Attribute VB_Name = "FrmRecJurosMes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    SQL = " SELECT * FROM RecJurosMes "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TxtCampanha = MFormat(TblCons("Campanha"), "99#,##")
        TxtJuros = MFormat(TblCons("Juros"), "99#,##")
        TxtJurosDv = MFormat(TblCons("JurosDv"), "99#,##")
        TxtCarencia = MFormat(TblCons("Carencia"), "9#")
        TxtDesconto = MNull(TblCons("Desconto"))
    End If
    Set TblCons = Nothing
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
Private Sub TxtCampanha_GotFocus()
    TxtCampanha.SelStart = 0
    TxtCampanha.SelLength = Len(TxtCampanha)
    TxtCampanha.BackColor = &H80000016
End Sub
Private Sub TxtCampanha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCampanha_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCampanha_LostFocus()
    TxtCampanha.BackColor = &H80000005
    If Len(TxtCampanha) <> 0 Then
        MascTip = "99#,##": MascCpo = TxtCampanha: Mascara: TxtCampanha = MascRet
    End If
End Sub
Private Sub TxtJuros_GotFocus()
    TxtJuros.SelStart = 0
    TxtJuros.SelLength = Len(TxtJuros)
    TxtJuros.BackColor = &H80000016
End Sub
Private Sub TxtJuros_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtJuros_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtJuros_LostFocus()
    TxtJuros.BackColor = &H80000005
    If Len(TxtJuros) <> 0 Then
        MascTip = "99#,##": MascCpo = TxtJuros: Mascara: TxtJuros = MascRet
    End If
End Sub

Private Sub TxtJurosDV_GotFocus()
    TxtJurosDv.SelStart = 0
    TxtJurosDv.SelLength = Len(TxtJurosDv)
    TxtJurosDv.BackColor = &H80000016
End Sub
Private Sub TxtJurosDV_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtJurosDV_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtJurosDV_LostFocus()
    TxtJurosDv.BackColor = &H80000005
    If Len(TxtJurosDv) <> 0 Then
        MascTip = "99#,##": MascCpo = TxtJurosDv: Mascara: TxtJurosDv = MascRet
    End If
End Sub
Private Sub TxtCarencia_GotFocus()
    TxtCarencia.SelStart = 0
    TxtCarencia.SelLength = Len(TxtCarencia)
    TxtCarencia.BackColor = &H80000016
End Sub
Private Sub TxtCarencia_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCarencia_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCarencia_LostFocus()
    TxtCarencia.BackColor = &H80000005
    If Len(TxtCarencia) <> 0 Then
        MascTip = "99#": MascCpo = TxtCarencia: Mascara: TxtCarencia = MascRet
    End If
End Sub
Private Sub TxtDesconto_DblClick()
    If Trim(TxtDesconto) = "" Then TxtDesconto = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtDesconto) = "X" Then TxtDesconto = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtDesconto_GotFocus()
    TxtDesconto.SelStart = 0
    TxtDesconto.SelLength = Len(TxtDesconto)
    TxtDesconto.BackColor = &H80000016
End Sub
Private Sub TxtDesconto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDesconto_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtDesconto_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDesconto_LostFocus()
    TxtDesconto.BackColor = &H80000005
End Sub
Private Sub Gravar_Click()
    SQL = " DELETE RecJurosMes"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO RecJurosMes(Campanha,Juros,JurosDv,Carencia,Desconto) VALUES (" + MSqlNum(TxtCampanha) + "," + MSqlNum(TxtJuros) + "," + MSqlNum(TxtJurosDv) + "," + MSqlNum(Carencia) + "," + MSqlStr(TxtDesconto) + ")"
    AbreTabela.SqlSELECT (SQL)
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
