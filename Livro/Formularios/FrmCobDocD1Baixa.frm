VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmCobDocD1Baixa 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Baixa Automática de Documentos-D1"
   ClientHeight    =   6405
   ClientLeft      =   45
   ClientTop       =   360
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
   Icon            =   "FrmCobDocD1Baixa.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   ShowInTaskbar   =   0   'False
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   30
      TabIndex        =   0
      Top             =   30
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
      Begin VB.CommandButton CmdVisualizar 
         Height          =   800
         Left            =   4080
         Picture         =   "FrmCobDocD1Baixa.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   17
         ToolTipText     =   "Relatório"
         Top             =   5220
         Width           =   3500
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   800
         Left            =   180
         Picture         =   "FrmCobDocD1Baixa.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   16
         ToolTipText     =   "Baixar"
         Top             =   5220
         Width           =   3500
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   800
         Left            =   7800
         Picture         =   "FrmCobDocD1Baixa.frx":149E
         Style           =   1  'Graphical
         TabIndex        =   18
         ToolTipText     =   "Sair"
         Top             =   5220
         Width           =   3500
      End
      Begin VB.Frame Frame1 
         Height          =   1740
         Left            =   8310
         TabIndex        =   9
         Top             =   3120
         Width           =   2600
         Begin VB.TextBox TxtBancoFin 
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
            Height          =   315
            Left            =   1900
            MaxLength       =   10
            TabIndex        =   14
            Top             =   880
            Width           =   615
         End
         Begin VB.TextBox TxtTipoMovimento 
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
            Height          =   315
            Left            =   1900
            MaxLength       =   3
            TabIndex        =   11
            Top             =   150
            Width           =   615
         End
         Begin VB.Label Label22 
            AutoSize        =   -1  'True
            Caption         =   "&Tipo de Movimento : "
            Height          =   210
            Left            =   100
            TabIndex        =   10
            Top             =   180
            Width           =   1470
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "&Banco Financeiro : "
            Height          =   210
            Left            =   100
            TabIndex        =   13
            Top             =   880
            Width           =   1395
         End
         Begin VB.Label LblTipomovimentoDescricao 
            Alignment       =   2  'Center
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   50
            TabIndex        =   12
            Top             =   510
            Width           =   2490
         End
         Begin VB.Label LblBancoDescricao 
            Alignment       =   2  'Center
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   50
            TabIndex        =   15
            Top             =   1250
            Width           =   2490
         End
      End
      Begin VB.TextBox TxtLiberacao 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   10410
         MaxLength       =   2
         TabIndex        =   8
         Top             =   2400
         Width           =   435
      End
      Begin Threed.SSFrame FraCod 
         Height          =   735
         Left            =   300
         TabIndex        =   1
         Top             =   570
         Width           =   4365
         _Version        =   65536
         _ExtentX        =   7699
         _ExtentY        =   1296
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
         Begin VB.TextBox TxtVencimento 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1980
            MaxLength       =   10
            TabIndex        =   3
            Top             =   240
            Width           =   1150
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Vencidos até :"
            Height          =   210
            Left            =   840
            TabIndex        =   2
            Top             =   300
            Width           =   1050
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   60
         Top             =   5940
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
      Begin Threed.SSFrame SSFrame2 
         Height          =   3435
         Left            =   270
         TabIndex        =   4
         Top             =   1740
         Width           =   7695
         _Version        =   65536
         _ExtentX        =   13573
         _ExtentY        =   6059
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
         Begin VB.ListBox ListaDocumento 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2400
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   5
            Top             =   510
            Width           =   7485
         End
         Begin VB.CheckBox ChkTodos 
            Caption         =   "Check1"
            Height          =   210
            Left            =   150
            TabIndex        =   19
            ToolTipText     =   "Marcar e Desmarcar Todos"
            Top             =   270
            Width           =   160
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "TOTAIS :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Left            =   810
            TabIndex        =   23
            Top             =   3060
            Width           =   720
         End
         Begin VB.Label LblTotalDocumento 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00F0F0FF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   4725
            TabIndex        =   22
            Top             =   3000
            Width           =   2850
         End
         Begin VB.Label LblTotalDocumentoSel 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFEF4&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   2085
            TabIndex        =   21
            Top             =   3000
            Width           =   2595
         End
         Begin VB.Label LblTitulo 
            BackColor       =   &H8000000D&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "   LOCAL DE COBRANÇA  EE BCO NUMERO  EMISSÃO  REGISTRO        VALOR"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H8000000E&
            Height          =   255
            Left            =   105
            TabIndex        =   20
            Top             =   270
            Width           =   7545
         End
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "D1"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   72
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   1650
         Left            =   5430
         TabIndex        =   6
         Top             =   120
         Width           =   1830
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1800
         Left            =   8310
         Picture         =   "FrmCobDocD1Baixa.frx":17A8
         Stretch         =   -1  'True
         Top             =   510
         Width           =   2550
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Dias para Liberação   :"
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
         Left            =   8310
         TabIndex        =   7
         Top             =   2520
         Width           =   1785
      End
   End
End
Attribute VB_Name = "FrmCobDocD1Baixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CheckOk As Boolean
Private Sub Form_Load()
    ServerOk = "OK"
    On Error Resume Next
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    TxtVencimento = CStr(TblWorkEmp("Data"))
    Me.Show
    DoEvents
    TxtLiberacao = "1"
    CarregaDocumento
    '**********************************************************************************
    Call Vinculo_Log(Me, "R", , TblWorkEmp("Empresa"))
    DescricaoTipomovimento
    DescricaoBancoFin
    '**********************************************************************************
End Sub
Private Sub TxtVencimento_GotFocus()
    If TxtVencimento = "" Or Val(TxtVencimento) = 0 Then
        TxtVencimento = CStr(TblWorkEmp("Data"))
    End If
    TxtVencimento.SelStart = 0
    TxtVencimento.SelLength = Len(TxtVencimento)
    TxtVencimento.BackColor = &H80000016
End Sub
Private Sub TxtVencimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVencimento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CarregaDocumento: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVencimento_LostFocus()
    TxtVencimento.BackColor = &H80000005
    If Len(TxtVencimento) <> 0 Then
        Set Foco = FrmCobDoc.TxtVencimento
        MascTip = "##/##/####": MascCpo = TxtVencimento: Mascara: TxtVencimento = MascRet
        If CDate(TxtVencimento) > CDate(Date) Then
            MsgBox "VERIFIQUE DATA DO VENCIMENTO" + Chr(13) + Chr(13) + "SUPERIOR DA DATA DE HOJE...", vbCritical, "Atenção !!!"
            TxtVencimento = Format(Date, "DD/MM/YYYY")
            TxtVencimento.SetFocus
        End If
    End If
End Sub
Private Sub CarregaDocumento()
    TotalDocumento = 0
    ListaDocumento.Clear
    LblTitulo = "   LOCAL DE COBRANÇA  EE BCO NUMERO  EMISSÃO  REGISTRO        VALOR": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT D.Cobrador,C.Nome,D.Loja,D.Banco,D.Documento,D.Entrada,D.Registro,D.Valor AS Valor" + Chr(13)
    SQL = SQL + " FROM  CobDoc D,CobCobrador C" + Chr(13)
    SQL = SQL + " WHERE D.Cobrador = C.Codigo" + Chr(13)
    SQL = SQL + " AND   D.Especie = " + MSqlStr("D1") + Chr(13)
    SQL = SQL + " AND   D.Vencimento <= " + MSqlDat(TxtVencimento) + Chr(13)
    SQL = SQL + " AND   D.PagamentoFlag = " + MSqlStr("00000000") + Chr(13)
    SQL = SQL + " ORDER BY  D.Cobrador,C.Nome,D.Loja,D.Banco,D.Agencia,D.Documento" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = TblCons("Cobrador") + " "
            Ms = Ms + MLeftSt(TblCons("Nome"), 15) + " "
            Ms = Ms + TblCons("Loja") + " "
            Ms = Ms + TblCons("Banco") + " "
            Ms = Ms + MLeftSt(TblCons("Documento"), 8) + " "
            Ms = Ms + Replace(Format(TblCons("Entrada"), "DD/MM/YY"), "/", "") + " "
            Ms = Ms + TblCons("Registro") + " "
            Ms = Ms + MFormat(TblCons("Valor"), "9.999.99#,##")
            ListaDocumento.AddItem (Ms)
            TotalDocumento = TotalDocumento + TblCons("Valor")
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LblTotalDocumentoSel.Caption = MFormat(0, "999.999.99#,##")
    LblTotalDocumento.Caption = MFormat(TotalDocumento, "999.999.99#,##")
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub ChkTodos_Click()
    CheckOk = True
    If ChkTodos.Value = 0 Then
        For A = 0 To ListaDocumento.ListCount - 1
            ListaDocumento.Selected(A) = False
        Next A
    Else
        For A = 0 To ListaDocumento.ListCount - 1
            ListaDocumento.Selected(A) = True
        Next A
    End If
    ListaDocumento.TopIndex = 0
    ListaDocumento.ListIndex = -1
    CheckOk = False
    Totalizar
End Sub
Private Sub ChkDocumento_Click()
    CheckOk = True
    ListaDocumento.Visible = False
    DoEvents
    If ChkDocumento.Value = 0 Then
        For A = 0 To ListaDocumento.ListCount - 1
            ListaDocumento.Selected(A) = False
        Next A
    Else
        For A = 0 To ListaDocumento.ListCount - 1
            ListaDocumento.Selected(A) = True
        Next A
    End If
    CheckOk = False
    ListaDocumento.Visible = True
    DoEvents
    Totalizar
End Sub
Private Sub ListaGtv_ItemCheck(Item As Integer)
    If CheckOk = True Then Exit Sub
    Totalizar
End Sub
Private Sub ListaDocumento_ItemCheck(Item As Integer)
    If CheckOk = True Then Exit Sub
    Totalizar
End Sub
Private Sub Totalizar()
    If CheckOk = True Then Exit Sub
    TotalDocumentoSel = 0
    For A = 0 To ListaDocumento.ListCount - 1
        If ListaDocumento.Selected(A) = True Then
            TotalDocumentoSel = TotalDocumentoSel + MVal(Right(ListaDocumento.List(A), 12))
        End If
    Next A
    '****************************************************************************************************************************
    LblTotalDocumentoSel.Caption = MFormat(TotalDocumentoSel, "999.999.99#,##")
    '****************************************************************************************************************************
End Sub
Private Sub TxtTipomovimento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoMovimento.SelStart = 0
    TxtTipoMovimento.SelLength = Len(TxtTipoMovimento)
    TxtTipoMovimento.BackColor = &H80000016
End Sub
Private Sub TxtTipomovimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoMovimento = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoMovimento
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipomovimento_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipomovimento_LostFocus()
    TxtTipoMovimento.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoMovimento) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoMovimento: Mascara: TxtTipoMovimento = MascRet
        DescricaoTipomovimento
    End If
End Sub
Private Sub DescricaoTipomovimento()
    If TxtTipoMovimento = "" Then Exit Sub
    If TxtTipoMovimento = "000" Then
        Me.Hide
        MsgBox "Tipo NÃO permitido para o Financeiro", vbExclamation, "Atenção !!!"
        Me.Show: DoEvents
        TxtTipoMovimento.SetFocus
        Exit Sub
    End If
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
    Set TblConsTm = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsTm.EOF) Then
        LblTipomovimentoDescricao.Caption = TblConsTm("Nome")
    Else
        LblTipomovimentoDescricao.Caption = ""
        If TxtTipoMovimento <> "" Then
            Me.Hide
            MsgBox "TipoMovimento NÃO Cadastrado", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            TxtTipoMovimento = ""
            TxtTipoMovimento.SetFocus
        End If
    End If
    Set TblConsTm = Nothing
End Sub
Private Sub TxtBancoFin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtBancoFin.SelStart = 0
    TxtBancoFin.SelLength = Len(TxtBancoFin)
    TxtBancoFin.BackColor = &H80000016
End Sub
Private Sub TxtBancoFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtBancoFin = ""
        FocoPoint = True
        Set Foco = Me.TxtBancoFin
        FrmGridCadBanco.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBancoFin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBancoFin_LostFocus()
    TxtBancoFin.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtBancoFin) <> 0 Then
        MascTip = "###": MascCpo = TxtBancoFin: Mascara: TxtBancoFin = MascRet
        DescricaoBancoFin
    End If
End Sub
Private Sub DescricaoBancoFin()
    SQL = "SELECT * FROM CadBanco WHERE Codigo = " + MSqlStr(TxtBancoFin) + Chr(13)
    SQL = SQL + Vinculo_GrupoEmpresa("AND", "Empresa", "Financeiro", TblWorkEmp("Empresa"))
    
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
            LblBancoDescricao.Caption = TblCons("Nome")
    Else
            LblBancoDescricao.Caption = ""
            If TxtBancoFin <> "" Then
                 MsgBox "  BANCO NÃO CADASTRADO OU" + Chr(13) + "NÃO PERTENCE A ESTA EMPRESA", vbExclamation, "Atenção !!!"
                 TxtBancoFin.SetFocus
            End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtLiberacao_GotFocus()
    If TxtLiberacao = "" Or Val(TxtLiberacao) = 0 Then
        TxtLiberacao = "1"
    End If
    TxtLiberacao.SelStart = 0
    TxtLiberacao.SelLength = Len(TxtLiberacao)
    TxtLiberacao.BackColor = &H80000016
End Sub
Private Sub TxtLiberacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLiberacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLiberacao_LostFocus()
    TxtLiberacao.BackColor = &H80000005
    If Len(TxtLiberacao) <> 0 Then
        MascTip = "9#": MascCpo = TxtLiberacao: Mascara: TxtLiberacao = MascRet
    End If
End Sub
Private Sub CmdImpOK_Click()
    If TxtVencimento = "" Then
        TxtVencimento.SetFocus
        Exit Sub
    End If
    If TxtTipoMovimento = "" Then
        TxtTipoMovimento.SetFocus
        Exit Sub
    End If
    If TxtBancoFin = "" Then
        TxtBancoFin.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtLiberacao = "" Then
        TxtBancoFin.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If PLstCount(ListaDocumento) = 0 Then
        MsgBox "Selecione pelo menos um Local ...", vbExclamation, "Atenção   !!!"
        ListaDocumento.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Me.Caption = "Baixando Documentos D1"
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    SQL = " UPDATE CobDoc SET " + Chr(13)
    SQL = SQL + " Alterado = " + MSqlDat(TblWorkEmp("Data")) + " , " + Chr(13)
    SQL = SQL + " Pagamento = Vencimento , " + Chr(13)
    SQL = SQL + " Liberacao  = " + MSqlDat(Format(TblWorkEmp("Data") + MVal(TxtLiberacao), "DD/MM/YYYY")) + " , " + Chr(13)
    SQL = SQL + " BaixaOk = " + MSqlStr("X") + "," + Chr(13)
    SQL = SQL + " TipoMovimento = " + MSqlStr(TxtTipoMovimento) + "," + Chr(13)
    SQL = SQL + " BancoFin = " + MSqlStr(TxtBancoFin) + Chr(13) + "," + Chr(13)
    SQL = SQL + " Deposito = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
    SQL = SQL + PLstSel("W", ListaDocumento, 10, "M43", True, "Registro")
    AbreTabela.SqlSELECT (SQL)
    '*********************** WRITE *****************************************************
    Arquivo.CommitTrans
    '*********************** WRITE *****************************************************
    Ms = "TipoMovimento=" + TxtTipoMovimento + ","
    Ms = Ms + "BancoFin=" + TxtBancoFin
    Call Vinculo_Log(Me, "W", Ms, TblWorkEmp("Empresa"))
    '**********************************************************************************
    Screen.MousePointer = 0
    Unload Me
End Sub
Private Sub CmdVisualizar_Click()
    If TxtVencimento = "" Then TxtVencimento.SetFocus: Exit Sub
    '****************************************************************************************************************************
    If PLstCount(ListaDocumento) = 0 Then
        MsgBox "Selecione pelo menos um Local ...", vbExclamation, "Atenção   !!!"
        ListaDocumento.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CobDocRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".CobDocRel  AS "
    SQL = SQL + " SELECT * FROM CobDoc" + Chr(13)
    SQL = SQL + PLstSel("W", ListaDocumento, 10, "M43", True, "Registro")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "CobDocD1Baixa.Rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Imprimir.Action = 1
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
