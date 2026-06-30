VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form FrmContTrocaClass 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Troca de Classificação "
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
   Icon            =   "FrmContTrocaClass.frx":0000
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
      Begin VB.OptionButton OptDebCre 
         Caption         =   "CREDITE"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   435
         Index           =   1
         Left            =   6630
         TabIndex        =   15
         Top             =   4170
         Width           =   3000
      End
      Begin VB.OptionButton OptDebCre 
         Caption         =   "DEBITE"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   435
         Index           =   0
         Left            =   3120
         TabIndex        =   14
         Top             =   4200
         Value           =   -1  'True
         Width           =   3000
      End
      Begin VB.Frame Frame2 
         Height          =   3500
         Left            =   4500
         TabIndex        =   2
         Top             =   210
         Width           =   6735
         Begin VB.TextBox TxtDataMin 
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
            ForeColor       =   &H8000000D&
            Height          =   315
            Left            =   2600
            MaxLength       =   10
            TabIndex        =   4
            Top             =   480
            Width           =   1500
         End
         Begin VB.TextBox TxtDataMax 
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
            ForeColor       =   &H8000000D&
            Height          =   315
            Left            =   4600
            MaxLength       =   10
            TabIndex        =   6
            Top             =   480
            Width           =   1500
         End
         Begin VB.TextBox TxtLote 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H8000000D&
            Height          =   555
            Left            =   4600
            MaxLength       =   6
            TabIndex        =   8
            Top             =   1170
            Width           =   1500
         End
         Begin VB.TextBox TxtContaDe 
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
            ForeColor       =   &H8000000D&
            Height          =   315
            Left            =   4600
            MaxLength       =   13
            TabIndex        =   11
            Top             =   2370
            Width           =   1500
         End
         Begin VB.TextBox TxtContaPara 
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
            ForeColor       =   &H8000000D&
            Height          =   315
            Left            =   4600
            MaxLength       =   13
            TabIndex        =   13
            Top             =   2850
            Width           =   1500
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "(DE) :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   285
            Left            =   2600
            TabIndex        =   10
            Top             =   2250
            Width           =   645
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   " (PARA) :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   285
            Left            =   2600
            TabIndex        =   12
            Top             =   2790
            Width           =   1035
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Período :"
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
            Left            =   150
            TabIndex        =   3
            Top             =   480
            Width           =   1050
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
            Left            =   4290
            TabIndex        =   5
            Top             =   510
            Width           =   90
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Lote  :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   2600
            TabIndex        =   7
            Top             =   1200
            Width           =   960
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Classificação :"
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
            Left            =   150
            TabIndex        =   9
            Top             =   2430
            Width           =   1680
         End
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   1000
         Left            =   6630
         Picture         =   "FrmContTrocaClass.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   5160
         Width           =   4000
      End
      Begin VB.CommandButton CmdOK 
         Caption         =   "&Trocar"
         Height          =   1000
         Left            =   750
         Picture         =   "FrmContTrocaClass.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   5160
         Width           =   4000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   3495
         Left            =   150
         TabIndex        =   1
         Top             =   195
         Width           =   4260
         _Version        =   65536
         _ExtentX        =   7514
         _ExtentY        =   6165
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
         Begin VB.Label LblMns 
            Alignment       =   2  'Center
            Caption         =   "Este Módulo Troca a Classificação de um Lote de Contas de acordo com o período selecionado ..."
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   915
            Left            =   270
            TabIndex        =   18
            Top             =   2400
            Width           =   3405
         End
         Begin VB.Image Image1 
            Height          =   2085
            Left            =   690
            Picture         =   "FrmContTrocaClass.frx":149E
            Stretch         =   -1  'True
            Top             =   180
            Width           =   2280
         End
      End
   End
End
Attribute VB_Name = "FrmContTrocaClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    TxtDataMin = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY")
    TxtDataMax = MDataUlt(Format(TblWorkEmp("Data"), "MMYY"))
    Me.Show
End Sub
Private Sub TxtDataMin_GotFocus()
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin)
    TxtDataMin.BackColor = &H80000016
End Sub
Private Sub TxtDataMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMin_LostFocus()
    If Len(TxtDataMin) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMin: Mascara: TxtDataMin = MascRet
    End If
    TxtDataMin.BackColor = &H80000005
End Sub
Private Sub TxtDataMax_GotFocus()
    TxtDataMax.SelStart = 0
    TxtDataMax.SelLength = Len(TxtDataMax)
    TxtDataMax.BackColor = &H80000016
End Sub
Private Sub TxtDataMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMax_LostFocus()
    If Len(TxtDataMax) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMax: Mascara: TxtDataMax = MascRet
    End If
    TxtDataMax.BackColor = &H80000005
End Sub
Private Sub TxtLote_GotFocus()
    TxtLote.SelStart = 0
    TxtLote.SelLength = Len(TxtLote)
    TxtLote.BackColor = &H80000016
End Sub
Private Sub TxtLote_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLote_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtLote_LostFocus()
    MensStatusBar ""
    If Len(TxtLote) <> 0 Then
        MascTip = "######": MascCpo = TxtLote: Mascara: TxtLote = MascRet
    End If
    TxtLote.BackColor = &H80000005
End Sub
Private Sub TxtContaDe_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtContaDe.SelStart = 0
    TxtContaDe.SelLength = Len(TxtContaDe)
    TxtContaDe.BackColor = &H80000016
End Sub
Private Sub TxtContaDe_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtContaDe = ""
        FocoPoint = True
        Set Foco = Me.TxtContaDe
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtContaDe_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtContaDe_LostFocus()
    MensStatusBar ""
    If Len(TxtContaDe) <> 0 Then
       If Len(TxtContaDe) <= 7 Then
            MascTip = "#####-#": MascCpo = Right(TxtContaDe, 7): Mascara
            SQL = "SELECT Classificacao FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Redutor = " + MSqlStr(MascRet)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then TxtContaDe = TblCons("Classificacao")
            Set TblCons = Nothing
        End If
        MascTip = "9############": MascCpo = TxtContaDe: Mascara: TxtContaDe = Left(Trim(MascRet), 11) + "-" + Right(MascRet, 1)
    End If
    TxtContaDe.BackColor = &H80000005
End Sub
Private Sub TxtContaPara_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtContaPara.SelStart = 0
    TxtContaPara.SelLength = Len(TxtContaPara)
    TxtContaPara.BackColor = &H80000016
End Sub
Private Sub TxtContaPara_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtContaPara = ""
        FocoPoint = True
        Set Foco = Me.TxtContaPara
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtContaPara_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtContaPara_LostFocus()
    MensStatusBar ""
    If Len(TxtContaPara) <> 0 Then
        If Len(TxtContaPara) <= 7 Then
            MascTip = "#####-#": MascCpo = Right(TxtContaPara, 7): Mascara
            SQL = "SELECT Classificacao FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Redutor = " + MSqlStr(MascRet)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then TxtContaPara = TblCons("Classificacao")
            Set TblCons = Nothing
        End If
        MascTip = "9############": MascCpo = TxtContaPara: Mascara: TxtContaPara = Left(Trim(MascRet), 11) + "-" + Right(MascRet, 1)
    End If
    TxtContaPara.BackColor = &H80000005
End Sub
Private Sub CmdOk_Click()
    If TxtContaDe = TxtContaPara Then
        Me.Hide
        MsgBox "Contas Iguais ...", vbExclamation, "Atenção"
        Me.Show: DoEvents
        TxtContaDe.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Vinculo_ContLancamento (TblWorkEmp("Data"))
    '****************************************************************************************************************************
    ContaDe = Right(TxtContaDe, 7)
    ContaPara = Right(TxtContaPara, 7)
    '****************************************************************************************************************************
    SQL = "SELECT Descricao FROM ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Redutor = " + AspTip + ContaDe + AspTip
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Elementar = " + MSqlStr("E")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "Conta " + TxtContaDe + " Não Cadastrado ou Não Elementar", vbInformation, "Atenção"
        TxtContaDe.SetFocus
        Set TblCons = Nothing
        Exit Sub
    End If
    '****************************************************************************************************************************
    NomeDe = TblCons("Descricao")
    '****************************************************************************************************************************
    SQL = "SELECT Descricao FROM ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Redutor = " + AspTip + ContaPara + AspTip
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Elementar = " + MSqlStr("E")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "Conta " + TxtContaPara + " Não Cadastrado ou Não Elementar", vbInformation, "Atenção"
        TxtContaPara.SetFocus
        Set TblCons = Nothing
        Exit Sub
    End If
    '****************************************************************************************************************************
    NomePara = TblCons("Descricao")
    '****************************************************************************************************************************
    Ms = "Deseja realmente TROCAR os lançamentos especificados ?" + Chr(13) + Chr(13) + Chr(13)
    Ms = Ms + "DE      : " + TxtContaDe + "  " + NomeDe + Chr(13)
    Ms = Ms + "PARA : " + TxtContaPara + "  " + NomePara + Chr(13)
    MsgSair = MsgBox(UCase(Ms), vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
    If MsgSair = vbYes Then
        Screen.MousePointer = vbHourglass
        '****************************************************************************************************************************
        If OptDebCre(0).Value = True Then
            SQL = "UPDATE ContLancamento SET " + Chr(13)
            SQL = SQL + " Debite = " + AspTip + ContaPara + AspTip + Chr(13)
            SQL = SQL + " WHERE  " + Chr(13)
            SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND  " + Chr(13)
            SQL = SQL + " Lote = " + MSqlStr(TxtLote) + Chr(13)
            SQL = SQL + " AND  " + Chr(13)
            SQL = SQL + " Debite = " + AspTip + ContaDe + AspTip + Chr(13)
            SQL = SQL + " AND  " + Chr(13)
            SQL = SQL + " Data BETWEEN  " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
       End If
       If OptDebCre(1).Value = True Then
            SQL = "UPDATE ContLancamento SET " + Chr(13)
            SQL = SQL + " Credite = " + AspTip + ContaPara + AspTip + Chr(13)
            SQL = SQL + " WHERE  " + Chr(13)
            SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND  " + Chr(13)
            SQL = SQL + " Lote = " + MSqlStr(TxtLote) + Chr(13)
            SQL = SQL + " AND  " + Chr(13)
            SQL = SQL + " Credite = " + AspTip + ContaDe + AspTip + Chr(13)
            SQL = SQL + " AND  " + Chr(13)
            SQL = SQL + " Data BETWEEN  " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
       End If
       '****************************************************************************************************************************
       Screen.MousePointer = 0
       TxtLote.SetFocus
    End If
End Sub
Private Sub TxtData_GotFocus()
    TxtData.SelStart = 0
    TxtData.SelLength = Len(TxtData)
End Sub
Private Sub TxtData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtData_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtData_LostFocus()
    If TxtData <> "" Then
        MascTip = "##/##/####": MascCpo = TxtData: Mascara: TxtData = MascRet
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) AS OK" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContLancamentoAlterado" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If TblCons("OK") <> 0 Then
        MDIForm1.CmdContAjuste.Picture = MDIForm1.ImgNao
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub


