VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmCadClienteEtq 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Etiquetas de Mala Direta"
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
   Icon            =   "FrmCadClienteEtq.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Crystal.CrystalReport Imprimir 
      Left            =   5640
      Top             =   5610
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
   Begin Threed.SSFrame FraImprimir 
      Height          =   6375
      Left            =   90
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      _Version        =   65536
      _ExtentX        =   20135
      _ExtentY        =   11245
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
      Begin Threed.SSFrame SSFrame1 
         Height          =   1965
         Left            =   240
         TabIndex        =   12
         Top             =   330
         Width           =   2265
         _Version        =   65536
         _ExtentX        =   3995
         _ExtentY        =   3466
         _StockProps     =   14
         Caption         =   "TIPO DE SELEÇÃO"
         ForeColor       =   255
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
         Font3D          =   2
         Begin Threed.SSOption OptFaixa 
            Height          =   285
            Left            =   180
            TabIndex        =   13
            Top             =   480
            Width           =   1500
            _Version        =   65536
            _ExtentX        =   2646
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "Faixa"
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
         Begin Threed.SSOption OptLista 
            Height          =   285
            Left            =   180
            TabIndex        =   14
            Top             =   960
            Width           =   1500
            _Version        =   65536
            _ExtentX        =   2646
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "Aleatório"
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
         Begin Threed.SSOption OptTexto 
            Height          =   285
            Left            =   180
            TabIndex        =   15
            Top             =   1440
            Width           =   1500
            _Version        =   65536
            _ExtentX        =   2646
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "Arquivo Texto"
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
      End
      Begin VB.ListBox Lista 
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4680
         Left            =   9240
         TabIndex        =   1
         Top             =   450
         Width           =   1635
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   500
         Left            =   360
         TabIndex        =   7
         Top             =   5595
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Cancelar"
         Height          =   500
         Left            =   6090
         TabIndex        =   8
         Top             =   5580
         Width           =   5000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   675
         Left            =   360
         TabIndex        =   2
         Top             =   4530
         Width           =   6000
         _Version        =   65536
         _ExtentX        =   10583
         _ExtentY        =   1191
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
         Begin VB.TextBox TxtCartaoFim 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   4500
            MaxLength       =   7
            TabIndex        =   6
            Top             =   270
            Width           =   1200
         End
         Begin VB.TextBox TxtCartaoIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2370
            MaxLength       =   7
            TabIndex        =   4
            Top             =   270
            Width           =   1200
         End
         Begin VB.Label LblAte 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   4020
            TabIndex        =   5
            Top             =   270
            Width           =   105
         End
         Begin VB.Label LblCartao 
            AutoSize        =   -1  'True
            Caption         =   "Faixa de Cartões :"
            Height          =   195
            Left            =   210
            TabIndex        =   3
            Top             =   270
            Width           =   1275
         End
      End
      Begin Threed.SSFrame FraArq 
         Height          =   675
         Left            =   330
         TabIndex        =   9
         Top             =   2850
         Width           =   6000
         _Version        =   65536
         _ExtentX        =   10583
         _ExtentY        =   1191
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
         Begin VB.TextBox TxtArq 
            Height          =   285
            Left            =   1290
            TabIndex        =   10
            Top             =   270
            Width           =   4440
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Arquivo  :"
            Height          =   195
            Left            =   210
            TabIndex        =   11
            Top             =   270
            Width           =   675
         End
      End
      Begin Threed.SSFrame SSFrame2 
         Height          =   1965
         Left            =   4050
         TabIndex        =   16
         Top             =   330
         Width           =   2265
         _Version        =   65536
         _ExtentX        =   3995
         _ExtentY        =   3466
         _StockProps     =   14
         Caption         =   "TIPO DE ETIQUETA"
         ForeColor       =   49152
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
         Font3D          =   2
         Begin Threed.SSOption OptEtq 
            Height          =   285
            Index           =   0
            Left            =   180
            TabIndex        =   17
            Top             =   570
            Width           =   1500
            _Version        =   65536
            _ExtentX        =   2646
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "Formulario"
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
         Begin Threed.SSOption OptEtq 
            Height          =   285
            Index           =   1
            Left            =   180
            TabIndex        =   18
            Top             =   1290
            Width           =   1500
            _Version        =   65536
            _ExtentX        =   2646
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "Argox Ribon"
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
      End
   End
End
Attribute VB_Name = "FrmCadClienteEtq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    '****************************************************************************************************************************
    SQL = "SELECT Min(CadCliente.Cartao) AS Resultado FROM CadCliente"
    SQL = SQL + " WHERE "
    SQL = SQL + " CartaoTransito = " + AspTip + "C" + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCons("Resultado"))) Then
        TxtCartaoIni = TblCons("Resultado")
    Else
        TxtCartaoIni = ""
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Max(CadCliente.Cartao) AS Resultado FROM CadCliente"
    SQL = SQL + " WHERE "
    SQL = SQL + " CartaoTransito = " + AspTip + "C" + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCons("Resultado"))) Then
        TxtCartaoFim = TblCons("Resultado")
    Else
        TxtCartaoFim = ""
    End If
    Set TblCons = Nothing
    Lista.Visible = False
    TxtCartaoIni.SetFocus
    FraArq.Visible = False
End Sub
Private Sub OptFaixa_Click(Value As Integer)
    LblCartao = "Faixa de Cartões :"
    FraArq.Visible = False
    '****************************************************************************************************************************
    SQL = "SELECT Min(CadCliente.Cartao) AS Resultado FROM CadCliente"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtCartaoIni = TblCons("Resultado")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Max(CadCliente.Cartao) AS Resultado FROM CadCliente"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtCartaoFim = TblCons("Resultado")
    Set TblCons = Nothing
    FraCod.Visible = True
    Lista.Visible = False
    Lista.Visible = False
    LblAte.Visible = True
    TxtCartaoFim.Visible = True
    TxtCartaoIni.SetFocus
End Sub
Private Sub OptLista_Click(Value As Integer)
    LblCartao = "Informe o Numero do Cartão :"
    FraCod.Visible = True
    FraArq.Visible = False
    TxtCartaoIni = ""
    TxtCartaoFim = ""
    Lista.Visible = True
    LblAte.Visible = False
    TxtCartaoFim.Visible = False
    TxtCartaoIni.SetFocus
End Sub
Private Sub OptTexto_Click(Value As Integer)
    Lista.Visible = True
    FraArq.Visible = True
    FraCod.Visible = False
    TxtCartaoIni = ""
    TxtCartaoFim = ""
    LblAte.Visible = False
    TxtCartaoFim.Visible = False
    TxtArq.SetFocus
End Sub
'*********************************************************************************************************************************
Private Sub OptEtq_Click(Index As Integer, Value As Integer)
    If OptFaixa.Value = True Or OptLista.Value = True Then
       TxtCartaoIni.SetFocus
    End If
    If OptTexto.Value = True Then
       TxtArq.SetFocus
    End If
End Sub
'*********************************************************************************************************************************
Private Sub TxtCartaoIni_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCartaoIni.SelStart = 0
    TxtCartaoIni.SelLength = Len(TxtCartaoIni)
    TxtCartaoIni.BackColor = &H80000016
End Sub
Private Sub TxtCartaoIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCartaoIni = ""
        FocoPoint = True
        Set Foco = Me.TxtCartaoIni
        FrmGridCadCliente.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCartaoIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr$(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCartaoIni_LostFocus()
    TxtCartaoIni.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCartaoIni) <> 0 Then
        MascTip = "#######": MascCpo = TxtCartaoIni: Mascara: TxtCartaoIni = MascRet
        If OptLista.Value = True Then
            If Val(TxtCartaoIni) <> 0 Then CarregaLista
        End If
    End If
End Sub
Private Sub CarregaLista()
    If TxtCartaoIni = "" Then Exit Sub
    Dim ETQ(999) As String
    For A = 1 To 999
        ETQ(A) = ""
    Next A
    AA = 0
    For A = 0 To Lista.ListCount
        If Lista.List(A) <> TxtCartaoIni Then
            If Val(Lista.List(A)) <> 0 Then
                AA = AA + 1
                ETQ(AA) = Lista.List(A)
            End If
        End If
    Next A
    Lista.Clear
    For A = 1 To AA
        Lista.AddItem ETQ(A)
    Next A
    Lista.AddItem TxtCartaoIni
    TxtCartaoIni.SetFocus
End Sub
Private Sub TxtCartaoFim_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCartaoFim.SelStart = 0
    TxtCartaoFim.SelLength = Len(TxtCartaoFim)
    TxtCartaoFim.BackColor = &H80000016
End Sub
Private Sub TxtCartaoFim_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCartaoFim = ""
        FocoPoint = True
        Set Foco = FrmRelCompraPed.TxtCartaoFim
        FrmGridCadCliente.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCartaoFim_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr$(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCartaoFim_LostFocus()
    TxtCartaoFim.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCartaoFim) <> 0 Then
        MascTip = "#######": MascCpo = TxtCartaoFim: Mascara: TxtCartaoFim = MascRet
    End If
End Sub
Private Sub TxtArq_GotFocus()
    TxtArq.SelStart = 0
    TxtArq.SelLength = Len(TxtArq)
    TxtArq.BackColor = &H80000016
End Sub
Private Sub TxtArq_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr$(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Not (ArquivExiste(TxtArq)) Then
            MsgBox "Arquivo Nao Existe ...", vbInformation, "Atenção !!!"
            TxtArq.SetFocus
            Exit Sub
        End If
        Lista.Clear
        Open TxtArq For Input As #1
        While Not (EOF(1))
            Line Input #1, W
            Lista.AddItem (MFormat(W, "#######"))
            DoEvents
        Wend
        Close #1
    End If
End Sub
Private Sub TxtArq_KeyPress_LostFocus()
    TxtArq.BackColor = &H80000005
End Sub
Private Sub CmdImpCancel_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If OptLista.Value = True Then
        TxtCartaoIni = ""
        TxtCartaoFim = ""
    End If
End Sub
Private Sub CmdImpOK_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If OptLista.Value = True Then
        TxtCartaoIni = ""
        TxtCartaoFim = ""
    End If
End Sub
Private Sub CmdImpOK_Click()
    If OptFaixa.Value = True Then
        If TxtCartaoIni = "" Or TxtCartaoFim = "" Then
            MsgBox "Faça uma seleção ...", vbCritical, "Atenção !!!"
            Exit Sub
        End If
    End If
    If OptLista.Value = True Or OptTexto.Value = True Then
        If Lista.ListCount = 0 Then
            MsgBox "Faça uma seleção ...", vbCritical, "Atenção !!!"
            Exit Sub
        End If
    End If
    Screen.MousePointer = vbHourglass
    '************************************************************************************************************************
    '************************************************************************************************************************
    '************************************************************************************************************************
    If OptEtq(0).Value = True Then
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        If OptFaixa.Value = True Then
            Imprimir.ReportFileName = CaminhoRelatorio + "CadClienteEtq.rpt"
            If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        End If
        If OptLista.Value = True Or OptTexto.Value = True Then
            Imprimir.ReportFileName = CaminhoRelatorio + "CadClienteEtqLst.rpt"
            If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        End If
        Imprimir.WindowTitle = "Etiquetas de Mala Direta"
        Imprimir.SelectionFormula = ""
        '********************************************* CRITERIO PARA FILTRAR FORNECEDOR *********************************************
        If OptFaixa.Value = True Then
            Imprimir.SelectionFormula = Imprimir.SelectionFormula + "{CadCliente.Cartao} in " + Chr(34) + TxtCartaoIni + Chr(34) + " to " + Chr(34) + TxtCartaoFim + Chr(34)
            Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND "
            Imprimir.SelectionFormula = Imprimir.SelectionFormula + "{CadCliente.CartaoTransito} = " + Chr(34) + "C" + Chr(34)
        End If
        If OptLista.Value = True Or OptTexto.Value = True Then
            SQL = "DELETE FROM CadClienteEtqLst"
            AbreTabela.SqlSELECT (SQL)
            For A = 0 To Lista.ListCount
                If Val(Lista.List(A)) <> 0 Then
                    SQL = "INSERT INTO CadClienteEtqLst(Sequencia,Cartao)"
                    SQL = SQL + " VALUES( "
                    MascTip = "####": MascCpo = A: Mascara
                    SQL = SQL + AspTip + MascRet + AspTip + ", "
                    SQL = SQL + AspTip + Lista.List(A) + AspTip + ") "
                    AbreTabela.SqlSELECT (SQL)
                    If A = Lista.ListCount Then Exit For
                End If
            Next A
            Lista.Clear
        End If
        Imprimir.Action = 1
    End If
    '************************************************************************************************************************
    '************************************************************************************************************************
    '************************************************************************************************************************
    If OptEtq(1).Value = True Then
        '********************************************************************************************************************
        If ArquivExiste("C:\Linner\EtqTrix.Txt") Then Kill "C:\Linner\EtqTrix.Txt"
        '********************************************************************************************************************
        SQL = "SELECT Cartao,Nome,CgcCpf FROM CadCliente"
        If OptFaixa.Value = True Then
           SQL = SQL + " WHERE Cartao BETWEEN " + MSqlStr(TxtCartaoIni) + " AND " + MSqlStr(TxtCartaoFim)
        End If
        If OptLista.Value = True Or OptTexto.Value = True Then
           SQL = SQL + PLstSel("W", Lista, 7, "L", False, "Cartao")
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
           TblCons.MoveFirst
           While Not (TblCons.EOF)
              Open "C:\Linner\EtqTrix.Txt" For Output As #1
              Print #1, TblWorkEmp("Fantasia")
              Print #1, TblCons("Nome")
              Print #1, TblCons("CgcCpf")
              Print #1, TblCons("Cartao")
              Close #1
              '********************************************************************************************************************
              Call MShell(CaminhoRelatorio + "EtqTrixC.Exe")
              '********************************************************************************************************************
              WhileNotArquivExiste ("C:\Linner\EtqTrix.Txt")
              '********************************************************************************************************************
              TblCons.MoveNext
           Wend
        
        End If
        Set TblCons = Nothing
    End If
    '************************************************************************************************************************
    '************************************************************************************************************************
    '************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
